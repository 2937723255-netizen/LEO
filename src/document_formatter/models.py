"""Pydantic models for format rules and personal template files."""

from __future__ import annotations

from enum import StrEnum

from pydantic import (
    BaseModel,
    ConfigDict,
    Field,
    StrictBool,
    StrictFloat,
    StrictInt,
    StrictStr,
    field_validator,
)


class StrictModel(BaseModel):
    """Base model that rejects unknown fields and unexpected coercion."""

    model_config = ConfigDict(extra="forbid", validate_assignment=True)


class RuleMode(StrEnum):
    """How a rule field should be applied."""

    MODIFY = "modify"
    KEEP = "keep"
    AUTO = "auto"


class RuleValue[T](StrictModel):
    """A single configurable rule value with an explicit application mode."""

    mode: RuleMode = RuleMode.MODIFY
    value: T


class Alignment(StrEnum):
    """Supported paragraph and table horizontal alignment values."""

    LEFT = "left"
    CENTER = "center"
    RIGHT = "right"
    JUSTIFY = "justify"
    AUTO = "auto"


class VerticalAlignment(StrEnum):
    """Supported table cell vertical alignment values."""

    TOP = "top"
    CENTER = "center"
    BOTTOM = "bottom"
    AUTO = "auto"


class TextRule(StrictModel):
    """Full-document text formatting rules."""

    font_style: RuleValue[StrictStr] = Field(default_factory=lambda: RuleValue(value="常规"))
    complex_font: RuleValue[StrictStr] = Field(default_factory=lambda: RuleValue(value="宋体"))
    complex_font_style: RuleValue[StrictStr] = Field(
        default_factory=lambda: RuleValue(value="常规")
    )
    complex_font_size_pt: RuleValue[StrictFloat] = Field(
        default_factory=lambda: RuleValue(value=12.0)
    )
    underline_style: RuleValue[StrictStr] = Field(default_factory=lambda: RuleValue(value="无"))
    underline_color: RuleValue[StrictStr] = Field(default_factory=lambda: RuleValue(value="自动"))
    italic: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(mode=RuleMode.KEEP, value=False)
    )
    strikethrough: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(mode=RuleMode.KEEP, value=False)
    )
    double_strikethrough: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(mode=RuleMode.KEEP, value=False)
    )
    superscript: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(mode=RuleMode.KEEP, value=False)
    )
    subscript: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(mode=RuleMode.KEEP, value=False)
    )
    small_caps: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(mode=RuleMode.KEEP, value=False)
    )
    all_caps: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(mode=RuleMode.KEEP, value=False)
    )
    character_scale_percent: RuleValue[StrictFloat] = Field(
        default_factory=lambda: RuleValue(value=100.0)
    )
    character_spacing_type: RuleValue[StrictStr] = Field(
        default_factory=lambda: RuleValue(value="标准")
    )
    character_spacing_value_cm: RuleValue[StrictFloat] = Field(
        default_factory=lambda: RuleValue(value=0.0)
    )
    character_position: RuleValue[StrictStr] = Field(
        default_factory=lambda: RuleValue(value="标准")
    )
    character_position_value_cm: RuleValue[StrictFloat] = Field(
        default_factory=lambda: RuleValue(value=0.0)
    )
    character_align_to_grid: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )
    chinese_font: RuleValue[StrictStr] = Field(default_factory=lambda: RuleValue(value="宋体"))
    english_font: RuleValue[StrictStr] = Field(
        default_factory=lambda: RuleValue(value="Times New Roman")
    )
    font_size_pt: RuleValue[StrictFloat] = Field(default_factory=lambda: RuleValue(value=12.0))
    font_color: RuleValue[StrictStr] = Field(default_factory=lambda: RuleValue(value="#000000"))
    bold: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(mode=RuleMode.KEEP, value=False)
    )
    preserve_existing_bold: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )
    underline: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(mode=RuleMode.KEEP, value=False)
    )
    preserve_existing_underline: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )
    skip_blank_content: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )


class ParagraphRule(StrictModel):
    """Paragraph layout rules for body content."""

    alignment: RuleValue[Alignment] = Field(
        default_factory=lambda: RuleValue(mode=RuleMode.AUTO, value=Alignment.JUSTIFY)
    )
    outline_level: RuleValue[StrictStr] = Field(default_factory=lambda: RuleValue(value="正文"))
    indent_before_chars: RuleValue[StrictFloat] = Field(
        default_factory=lambda: RuleValue(value=0.0)
    )
    indent_after_chars: RuleValue[StrictFloat] = Field(
        default_factory=lambda: RuleValue(value=0.0)
    )
    special_indent: RuleValue[StrictStr] = Field(
        default_factory=lambda: RuleValue(value="首行缩进")
    )
    first_line_indent_chars: RuleValue[StrictFloat] = Field(
        default_factory=lambda: RuleValue(value=2.0)
    )
    adjust_right_indent_to_grid: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )
    space_before_lines: RuleValue[StrictFloat] = Field(
        default_factory=lambda: RuleValue(value=0.0)
    )
    space_after_lines: RuleValue[StrictFloat] = Field(default_factory=lambda: RuleValue(value=0.0))
    line_spacing_type: RuleValue[StrictStr] = Field(
        default_factory=lambda: RuleValue(value="多倍行距")
    )
    line_spacing: RuleValue[StrictFloat] = Field(default_factory=lambda: RuleValue(value=1.5))
    paragraph_align_to_grid: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )
    space_before_pt: RuleValue[StrictFloat] = Field(default_factory=lambda: RuleValue(value=0.0))
    space_after_pt: RuleValue[StrictFloat] = Field(default_factory=lambda: RuleValue(value=0.0))
    preserve_pagination_settings: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )
    widow_control: RuleValue[StrictBool] = Field(default_factory=lambda: RuleValue(value=True))
    keep_with_next: RuleValue[StrictBool] = Field(default_factory=lambda: RuleValue(value=False))
    keep_together: RuleValue[StrictBool] = Field(default_factory=lambda: RuleValue(value=False))
    page_break_before: RuleValue[StrictBool] = Field(default_factory=lambda: RuleValue(value=False))
    chinese_line_break_control: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )
    allow_western_word_break: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=False)
    )
    allow_punctuation_overflow: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )
    allow_line_start_punctuation_compress: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=False)
    )
    auto_space_chinese_western: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )
    auto_space_chinese_number: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )
    text_alignment: RuleValue[StrictStr] = Field(default_factory=lambda: RuleValue(value="自动"))


class HeadingNumberPattern(StrEnum):
    """Built-in heading numbering patterns for rule-based detection."""

    CHINESE_TOP_LEVEL = "一、"
    CHINESE_BRACKETED = "（一）"
    ARABIC_DOT = "1."
    ARABIC_COMMA = "1、"


class HeadingRule(StrictModel):
    """Heading recognition and formatting rules."""

    enabled: RuleValue[StrictBool] = Field(default_factory=lambda: RuleValue(value=True))
    detect_by_word_style: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )
    custom_style_names: RuleValue[list[StrictStr]] = Field(
        default_factory=lambda: RuleValue[list[StrictStr]](value=[])
    )
    detect_by_numbering: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )
    numbering_patterns: RuleValue[list[HeadingNumberPattern]] = Field(
        default_factory=lambda: RuleValue(
            value=[
                HeadingNumberPattern.CHINESE_TOP_LEVEL,
                HeadingNumberPattern.CHINESE_BRACKETED,
                HeadingNumberPattern.ARABIC_DOT,
                HeadingNumberPattern.ARABIC_COMMA,
            ]
        )
    )
    font: RuleValue[StrictStr] = Field(default_factory=lambda: RuleValue(value="黑体"))
    font_size_pt: RuleValue[StrictFloat] = Field(default_factory=lambda: RuleValue(value=14.0))
    custom_regex_patterns: RuleValue[list[StrictStr]] = Field(
        default_factory=lambda: RuleValue[list[StrictStr]](value=[])
    )
    keywords: RuleValue[list[StrictStr]] = Field(
        default_factory=lambda: RuleValue[list[StrictStr]](value=[])
    )
    max_heading_length: RuleValue[StrictInt] = Field(default_factory=lambda: RuleValue(value=120))
    bold: RuleValue[StrictBool] = Field(default_factory=lambda: RuleValue(value=True))
    alignment: RuleValue[Alignment] = Field(
        default_factory=lambda: RuleValue(value=Alignment.CENTER)
    )
    space_before_pt: RuleValue[StrictFloat] = Field(default_factory=lambda: RuleValue(value=6.0))
    space_after_pt: RuleValue[StrictFloat] = Field(default_factory=lambda: RuleValue(value=6.0))
    adjust_blank_lines_around_heading: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(mode=RuleMode.AUTO, value=False)
    )


class TableRule(StrictModel):
    """Table text, alignment, cleanup, and structure-preservation rules."""

    skip_all_table_formatting: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=False)
    )

    font: RuleValue[StrictStr] = Field(default_factory=lambda: RuleValue(value="宋体"))
    font_size_pt: RuleValue[StrictFloat] = Field(default_factory=lambda: RuleValue(value=10.5))
    horizontal_alignment: RuleValue[Alignment] = Field(
        default_factory=lambda: RuleValue(value=Alignment.CENTER)
    )
    vertical_alignment: RuleValue[VerticalAlignment] = Field(
        default_factory=lambda: RuleValue(value=VerticalAlignment.CENTER)
    )
    remove_leading_trailing_blank_lines: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )
    remove_repeated_extra_line_breaks: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )
    preserve_normal_paragraphs: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )
    preserve_column_width: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )
    preserve_row_height: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )
    preserve_borders: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )
    preserve_merged_cells: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )
    process_nested_tables: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(mode=RuleMode.AUTO, value=False)
    )


class TableTailRule(StrictModel):
    """Rules for preserving special signature or approval rows at the end of tables."""

    enabled: RuleValue[StrictBool] = Field(default_factory=lambda: RuleValue(value=True))
    rows_to_check: RuleValue[StrictInt] = Field(default_factory=lambda: RuleValue(value=4))
    preserve_if_row_has_one_or_two_cells: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )
    skip_keywords: RuleValue[list[StrictStr]] = Field(
        default_factory=lambda: RuleValue(
            value=["签字", "审核", "审批", "日期", "监理", "施工", "建设单位"]
        )
    )
    write_skip_to_report: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )

    @field_validator("rows_to_check")
    @classmethod
    def validate_rows_to_check(cls, rule: RuleValue[int]) -> RuleValue[int]:
        """Keep the tail scan range small and explicit."""
        if rule.value < 1 or rule.value > 20:
            msg = "rows_to_check must be between 1 and 20"
            raise ValueError(msg)
        return rule


class ProtectionRule(StrictModel):
    """Conservative document-structure protection switches."""

    protect_paper_size: RuleValue[StrictBool] = Field(default_factory=lambda: RuleValue(value=True))
    protect_page_orientation: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )
    protect_margins: RuleValue[StrictBool] = Field(default_factory=lambda: RuleValue(value=True))
    protect_section_breaks: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )
    protect_page_breaks: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )
    protect_header: RuleValue[StrictBool] = Field(default_factory=lambda: RuleValue(value=True))
    protect_footer: RuleValue[StrictBool] = Field(default_factory=lambda: RuleValue(value=True))
    protect_page_numbers: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )
    protect_images: RuleValue[StrictBool] = Field(default_factory=lambda: RuleValue(value=True))
    protect_text_boxes: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )
    protect_table_of_contents: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=True)
    )
    protect_comments: RuleValue[StrictBool] = Field(default_factory=lambda: RuleValue(value=True))
    protect_revisions: RuleValue[StrictBool] = Field(default_factory=lambda: RuleValue(value=True))
    protect_selected_pages_enabled: RuleValue[StrictBool] = Field(
        default_factory=lambda: RuleValue(value=False)
    )
    protected_page_ranges: RuleValue[StrictStr] = Field(default_factory=lambda: RuleValue(value=""))
    protected_pages_note: RuleValue[StrictStr] = Field(default_factory=lambda: RuleValue(value=""))


class FormatTemplate(StrictModel):
    """A complete personal formatting template."""

    name: str = Field(default="默认模板", min_length=1, max_length=80)
    description: str = ""
    text: TextRule = Field(default_factory=TextRule)
    paragraph: ParagraphRule = Field(default_factory=ParagraphRule)
    heading: HeadingRule = Field(default_factory=HeadingRule)
    table: TableRule = Field(default_factory=TableRule)
    table_tail: TableTailRule = Field(default_factory=TableTailRule)
    protection: ProtectionRule = Field(default_factory=ProtectionRule)

    @field_validator("name")
    @classmethod
    def validate_name(cls, value: str) -> str:
        """Reject blank or path-like template names."""
        stripped = value.strip()
        invalid_chars = set('<>:"/\\|?*')
        if not stripped:
            msg = "template name cannot be blank"
            raise ValueError(msg)
        if stripped in {".", ".."} or ".." in stripped:
            msg = "template name cannot contain path traversal"
            raise ValueError(msg)
        if any(char in invalid_chars for char in stripped):
            msg = "template name contains invalid filename characters"
            raise ValueError(msg)
        return stripped
