"""Table formatting and table-cell cleanup helpers."""

from __future__ import annotations

from dataclasses import dataclass, field

from docx.document import Document as DocumentObject
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.table import Table, _Cell, _Row
from docx.text.paragraph import Paragraph
from docx.text.run import Run

from document_formatter.exceptions import FormattingSafetyError
from document_formatter.models import (
    Alignment,
    FormatTemplate,
    RuleMode,
    TableRule,
    TableTailRule,
)

_ALIGNMENT_MAP = {
    Alignment.LEFT: WD_ALIGN_PARAGRAPH.LEFT,
    Alignment.CENTER: WD_ALIGN_PARAGRAPH.CENTER,
    Alignment.RIGHT: WD_ALIGN_PARAGRAPH.RIGHT,
    Alignment.JUSTIFY: WD_ALIGN_PARAGRAPH.JUSTIFY,
}
_TAIL_KEYWORDS = (
    "签字",
    "签章",
    "审核",
    "审批",
    "日期",
    "监理单位",
    "施工单位",
    "建设单位",
    "项目负责人",
    "总监理工程师",
)
_UNSAFE_PARAGRAPH_TAGS = {
    qn("w:drawing"),
    qn("w:pict"),
    qn("w:object"),
    qn("w:fldChar"),
    qn("w:instrText"),
    qn("w:hyperlink"),
}


@dataclass(frozen=True)
class TableStructureSnapshot:
    """Table structure values that must remain unchanged after formatting."""

    table_count: int
    row_counts: tuple[int, ...]
    cell_counts: tuple[int, ...]
    merge_signatures: tuple[str, ...]
    image_count: int
    text_character_count: int

    @classmethod
    def from_document(cls, document: DocumentObject) -> TableStructureSnapshot:
        """Capture recursive table structure from a document."""
        tables = _collect_tables(document.tables)
        rows = [row for table in tables for row in table.rows]
        cells = [_unique_cells(row) for row in rows]
        return cls(
            table_count=len(tables),
            row_counts=tuple(len(table.rows) for table in tables),
            cell_counts=tuple(len(row_cells) for row_cells in cells),
            merge_signatures=tuple(
                _merge_signature(cell) for row_cells in cells for cell in row_cells
            ),
            image_count=_count_table_images(tables),
            text_character_count=sum(
                len("".join(cell.text.split())) for row_cells in cells for cell in row_cells
            ),
        )


@dataclass
class TableFormatReport:
    """Report of table formatting and skipped areas."""

    formatted_tables: int = 0
    formatted_cells: int = 0
    cleaned_paragraphs: int = 0
    skipped_tables: list[str] = field(default_factory=list)
    skipped_rows: list[str] = field(default_factory=list)
    skipped_cells: list[str] = field(default_factory=list)
    skipped_runs: list[str] = field(default_factory=list)
    before_snapshot: TableStructureSnapshot | None = None
    after_snapshot: TableStructureSnapshot | None = None


def format_document_tables(
    document: DocumentObject,
    template: FormatTemplate,
    skip_table_indexes: set[int] | None = None,
) -> TableFormatReport:
    """Format document tables and verify protected table structure is unchanged."""
    report = TableFormatReport(before_snapshot=TableStructureSnapshot.from_document(document))
    if (
        template.table.skip_all_table_formatting.mode is RuleMode.MODIFY
        and template.table.skip_all_table_formatting.value
    ):
        report.skipped_tables.extend(
            f"table {index} skipped because all table formatting is disabled"
            for index, _table in enumerate(document.tables)
        )
        report.after_snapshot = TableStructureSnapshot.from_document(document)
        return report
    skip_indexes = skip_table_indexes or set()
    for index, table in enumerate(document.tables):
        if index in skip_indexes:
            report.skipped_tables.append(f"table {index} skipped by user rule")
            continue
        _format_table(table, template.table, template.table_tail, report, path=f"table {index}")
    report.after_snapshot = TableStructureSnapshot.from_document(document)
    if report.before_snapshot != report.after_snapshot:
        msg = "table formatting changed protected table structure"
        raise FormattingSafetyError(msg)
    return report


def _format_table(
    table: Table,
    table_rule: TableRule,
    tail_rule: TableTailRule,
    report: TableFormatReport,
    path: str,
) -> None:
    skipped_row_indexes = _tail_rows_to_skip(table, tail_rule, report, path)
    for row_index, row in enumerate(table.rows):
        if row_index in skipped_row_indexes:
            continue
        for cell_index, cell in enumerate(_unique_cells(row)):
            cell_path = f"{path} row {row_index} cell {cell_index}"
            _format_cell(cell, table_rule, report, cell_path)
            if (
                table_rule.process_nested_tables.mode is RuleMode.MODIFY
                and table_rule.process_nested_tables.value
            ):
                for nested_index, nested_table in enumerate(cell.tables):
                    _format_table(
                        nested_table,
                        table_rule,
                        tail_rule,
                        report,
                        path=f"{cell_path} nested {nested_index}",
                    )
    report.formatted_tables += 1


def _format_cell(
    cell: _Cell,
    table_rule: TableRule,
    report: TableFormatReport,
    path: str,
) -> None:
    _set_vertical_alignment(cell, table_rule)
    _clean_cell_paragraphs(cell, table_rule, report, path)
    for paragraph in cell.paragraphs:
        if table_rule.horizontal_alignment.mode is RuleMode.MODIFY:
            paragraph.alignment = _ALIGNMENT_MAP[table_rule.horizontal_alignment.value]
        for run in paragraph.runs:
            _format_table_run(run, table_rule, report, path)
    report.formatted_cells += 1


def _format_table_run(
    run: Run,
    table_rule: TableRule,
    report: TableFormatReport,
    path: str,
) -> None:
    if _run_has_unsafe_child(run):
        report.skipped_runs.append(f"{path}: skipped protected run")
        return
    if not run.text:
        return
    if table_rule.font.mode is RuleMode.MODIFY:
        _set_run_font(run, table_rule.font.value)
    if table_rule.font_size_pt.mode is RuleMode.MODIFY:
        run.font.size = Pt(table_rule.font_size_pt.value)


def _clean_cell_paragraphs(
    cell: _Cell,
    table_rule: TableRule,
    report: TableFormatReport,
    path: str,
) -> None:
    remove_edges = (
        table_rule.remove_leading_trailing_blank_lines.mode is RuleMode.MODIFY
        and table_rule.remove_leading_trailing_blank_lines.value
    )
    remove_repeated = (
        table_rule.remove_repeated_extra_line_breaks.mode is RuleMode.MODIFY
        and table_rule.remove_repeated_extra_line_breaks.value
    )
    if not (remove_edges or remove_repeated):
        return
    paragraphs = list(cell.paragraphs)
    removable_indexes: set[int] = set()
    if remove_edges:
        removable_indexes.update(_leading_blank_indexes(paragraphs))
        removable_indexes.update(_trailing_blank_indexes(paragraphs))
    if remove_repeated:
        removable_indexes.update(_repeated_blank_indexes(paragraphs))
    for index in sorted(removable_indexes, reverse=True):
        if len(cell.paragraphs) <= 1:
            report.skipped_cells.append(f"{path}: kept final required paragraph")
            continue
        paragraph = cell.paragraphs[index]
        if not _is_safe_blank_paragraph(paragraph):
            report.skipped_cells.append(f"{path}: skipped unsafe blank paragraph")
            continue
        paragraph._element.getparent().remove(paragraph._element)
        report.cleaned_paragraphs += 1


def _tail_rows_to_skip(
    table: Table,
    tail_rule: TableTailRule,
    report: TableFormatReport,
    path: str,
) -> set[int]:
    if tail_rule.enabled.mode is not RuleMode.MODIFY or not tail_rule.enabled.value:
        return set()
    rows = list(table.rows)
    start = max(0, len(rows) - tail_rule.rows_to_check.value)
    skipped: set[int] = set()
    keywords = tuple(dict.fromkeys([*tail_rule.skip_keywords.value, *_TAIL_KEYWORDS]))
    for row_index in range(start, len(rows)):
        row = rows[row_index]
        cells = _unique_cells(row)
        row_text = " ".join(cell.text for cell in cells)
        effective_cells = [cell for cell in cells if cell.text.strip()]
        has_keyword = any(keyword in row_text for keyword in keywords)
        few_effective_cells = len(effective_cells) <= 2
        if has_keyword or few_effective_cells:
            skipped.add(row_index)
            reason = "keyword" if has_keyword else "conservative tail row"
            report.skipped_rows.append(
                f"{path} row {row_index}: skipped special tail area ({reason})"
            )
    return skipped


def _leading_blank_indexes(paragraphs: list[Paragraph]) -> set[int]:
    indexes: set[int] = set()
    for index, paragraph in enumerate(paragraphs):
        if _is_blank_paragraph(paragraph):
            indexes.add(index)
            continue
        break
    return indexes


def _trailing_blank_indexes(paragraphs: list[Paragraph]) -> set[int]:
    indexes: set[int] = set()
    for offset, paragraph in enumerate(reversed(paragraphs)):
        if _is_blank_paragraph(paragraph):
            indexes.add(len(paragraphs) - offset - 1)
            continue
        break
    return indexes


def _repeated_blank_indexes(paragraphs: list[Paragraph]) -> set[int]:
    indexes: set[int] = set()
    previous_blank = False
    for index, paragraph in enumerate(paragraphs):
        current_blank = _is_blank_paragraph(paragraph)
        if current_blank and previous_blank:
            indexes.add(index)
        previous_blank = current_blank
    return indexes


def _is_blank_paragraph(paragraph: Paragraph) -> bool:
    return not paragraph.text.strip()


def _is_safe_blank_paragraph(paragraph: Paragraph) -> bool:
    if not _is_blank_paragraph(paragraph):
        return False
    return not any(element.tag in _UNSAFE_PARAGRAPH_TAGS for element in paragraph._p.iter())


def _collect_tables(tables: list[Table]) -> list[Table]:
    collected: list[Table] = []
    for table in tables:
        collected.append(table)
        for row in table.rows:
            for cell in _unique_cells(row):
                collected.extend(_collect_tables(cell.tables))
    return collected


def _unique_cells(row: _Row) -> list[_Cell]:
    cells: list[_Cell] = []
    seen: set[int] = set()
    for cell in row.cells:
        marker = id(cell._tc)
        if marker in seen:
            continue
        seen.add(marker)
        cells.append(cell)
    return cells


def _merge_signature(cell: _Cell) -> str:
    tc_pr = cell._tc.tcPr
    grid_span = tc_pr.gridSpan.val if tc_pr is not None and tc_pr.gridSpan is not None else ""
    v_merge = tc_pr.vMerge.val if tc_pr is not None and tc_pr.vMerge is not None else ""
    return f"{grid_span}:{v_merge}"


def _count_table_images(tables: list[Table]) -> int:
    return sum(
        1
        for table in tables
        for element in table._tbl.iter()
        if element.tag in {qn("w:drawing"), qn("w:pict")}
    )


def _set_vertical_alignment(cell: _Cell, table_rule: TableRule) -> None:
    if table_rule.vertical_alignment.mode is not RuleMode.MODIFY:
        return
    tc_pr = cell._tc.get_or_add_tcPr()
    v_align = tc_pr.first_child_found_in("w:vAlign")
    if v_align is None:
        v_align = OxmlElement("w:vAlign")
        tc_pr.append(v_align)
    v_align.set(qn("w:val"), table_rule.vertical_alignment.value.value)


def _set_run_font(run: Run, font_name: str) -> None:
    run.font.name = font_name
    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.rFonts
    if r_fonts is None:
        r_fonts = r_pr._add_rFonts()
    r_fonts.set(qn("w:ascii"), font_name)
    r_fonts.set(qn("w:hAnsi"), font_name)
    r_fonts.set(qn("w:eastAsia"), font_name)
    r_fonts.set(qn("w:cs"), font_name)


def _run_has_unsafe_child(run: Run) -> bool:
    unsafe_tags = {
        qn("w:drawing"),
        qn("w:pict"),
        qn("w:object"),
        qn("w:fldChar"),
        qn("w:instrText"),
    }
    return any(child.tag in unsafe_tags for child in run._r.iterchildren())
