"""High-level orchestration for safe in-memory Word document formatting."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

from docx.document import Document as DocumentObject

from document_formatter.exceptions import FormattingSafetyError
from document_formatter.heading import HeadingFormatReport, format_heading, identify_headings
from document_formatter.models import FormatTemplate
from document_formatter.paragraph_formatter import ParagraphFormatReport, format_paragraph

_DRAWING_TAG_SUFFIX = "}drawing"
_PICT_TAG_SUFFIX = "}pict"


@dataclass(frozen=True)
class DocumentStructureSnapshot:
    """Counts that must remain stable after text and paragraph formatting."""

    body_character_count: int
    paragraph_count: int
    table_count: int
    section_count: int
    image_count: int

    @classmethod
    def from_document(cls, document: DocumentObject) -> DocumentStructureSnapshot:
        """Create a protection snapshot from the current document object."""
        return cls(
            body_character_count=sum(len(paragraph.text) for paragraph in document.paragraphs),
            paragraph_count=len(document.paragraphs),
            table_count=len(document.tables),
            section_count=len(document.sections),
            image_count=_count_images(document),
        )


@dataclass
class DocumentFormatReport:
    """Structured report for one formatting pass."""

    paragraph_report: ParagraphFormatReport = field(default_factory=ParagraphFormatReport)
    heading_report: HeadingFormatReport = field(default_factory=HeadingFormatReport)
    skipped_objects: list[str] = field(default_factory=list)
    before_snapshot: DocumentStructureSnapshot | None = None
    after_snapshot: DocumentStructureSnapshot | None = None


def format_body_text_and_paragraphs(
    document: DocumentObject,
    template: FormatTemplate,
) -> DocumentFormatReport:
    """Format only body-level paragraphs and verify protected structure did not change."""
    report = DocumentFormatReport()
    report.before_snapshot = DocumentStructureSnapshot.from_document(document)

    for paragraph in document.paragraphs:
        if _paragraph_contains_protected_object(paragraph._p):
            report.skipped_objects.append("paragraph contains image or protected object")
            continue
        format_paragraph(paragraph, template.text, template.paragraph, report.paragraph_report)

    report.after_snapshot = DocumentStructureSnapshot.from_document(document)
    if report.before_snapshot != report.after_snapshot:
        msg = "formatting changed protected document structure"
        raise FormattingSafetyError(msg)
    return report


def format_body_headings(
    document: DocumentObject,
    template: FormatTemplate,
) -> DocumentFormatReport:
    """Format only recognized body headings and verify protected structure did not change."""
    report = DocumentFormatReport()
    report.before_snapshot = DocumentStructureSnapshot.from_document(document)
    recognitions = identify_headings(list(document.paragraphs), template.heading)
    for recognition in recognitions:
        paragraph = document.paragraphs[recognition.paragraph_index]
        if _paragraph_contains_protected_object(paragraph._p):
            report.skipped_objects.append("heading paragraph contains image or protected object")
            continue
        format_heading(paragraph, template.heading, recognition, report.heading_report)
    report.after_snapshot = DocumentStructureSnapshot.from_document(document)
    if report.before_snapshot != report.after_snapshot:
        msg = "heading formatting changed protected document structure"
        raise FormattingSafetyError(msg)
    return report


def _count_images(document: DocumentObject) -> int:
    return sum(
        1
        for element in document.element.body.iter()
        if element.tag.endswith(_DRAWING_TAG_SUFFIX) or element.tag.endswith(_PICT_TAG_SUFFIX)
    )


def _paragraph_contains_protected_object(paragraph_element: Any) -> bool:
    return any(
        element.tag.endswith(_DRAWING_TAG_SUFFIX) or element.tag.endswith(_PICT_TAG_SUFFIX)
        for element in paragraph_element.iter()
    )
