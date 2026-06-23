"""Streamlit UI for the local Word batch formatting tool."""

from __future__ import annotations

import json
import logging
import shutil
import zipfile
from dataclasses import dataclass
from hashlib import sha256
from html import escape
from pathlib import Path
from typing import Any, cast

import streamlit as st
from pydantic import ValidationError

from document_formatter.batch_processor import process_batch
from document_formatter.models import (
    Alignment,
    FormatTemplate,
    RuleMode,
    RuleValue,
    VerticalAlignment,
)
from document_formatter.report_generator import BatchSummaryReport
from document_formatter.scanner import DocumentScanFailure, scan_document
from document_formatter.template_manager import TemplateManager

APP_VERSION = "0.1.0"
PROJECT_ROOT = Path(__file__).resolve().parent
TEMPLATE_DIR = PROJECT_ROOT / "templates"
RUNTIME_DIR = PROJECT_ROOT / ".runtime"
UPLOAD_DIR = RUNTIME_DIR / "uploads"
LOG_DIR = RUNTIME_DIR / "logs"
DEFAULT_BACKUP_DIR = PROJECT_ROOT / "backup"
DEFAULT_OUTPUT_DIR = PROJECT_ROOT / "output"
DEFAULT_REPORTS_DIR = PROJECT_ROOT / "reports"
MAX_UPLOAD_FILE_SIZE = 200 * 1024 * 1024
MAX_UPLOAD_TOTAL_SIZE = 500 * 1024 * 1024
_FONT_SIZE_OPTIONS: dict[str, float] = {
    "初号": 42.0,
    "小初": 36.0,
    "一号": 26.0,
    "小一": 24.0,
    "二号": 22.0,
    "小二": 18.0,
    "三号": 16.0,
    "小三": 15.0,
    "四号": 14.0,
    "小四": 12.0,
    "五号": 10.5,
    "小五": 9.0,
    "六号": 7.5,
    "小六": 6.5,
    "七号": 5.5,
    "八号": 5.0,
}
_CHINESE_FONT_OPTIONS = [
    "宋体",
    "仿宋",
    "黑体",
    "楷体",
    "微软雅黑",
    "方正仿宋",
    "方正黑体",
    "方正楷体",
    "华文宋体",
    "华文仿宋",
    "华文黑体",
    "华文楷体",
]
_WESTERN_FONT_OPTIONS = [
    "Times New Roman",
    "Arial",
    "Calibri",
    "Cambria",
    "Courier New",
    "Georgia",
    "Verdana",
    "SimSun",
]
_TEXT_STRING_RULE_FIELDS = {
    "font_style",
    "complex_font",
    "complex_font_style",
    "underline_style",
    "underline_color",
    "character_spacing_type",
    "character_position",
}
_TEXT_FLOAT_RULE_FIELDS = {
    "complex_font_size_pt",
    "character_scale_percent",
    "character_spacing_value_cm",
    "character_position_value_cm",
}
_TEXT_BOOL_RULE_FIELDS = {
    "italic",
    "strikethrough",
    "double_strikethrough",
    "superscript",
    "subscript",
    "small_caps",
    "all_caps",
    "character_align_to_grid",
}
_PARAGRAPH_STRING_RULE_FIELDS = {
    "outline_level",
    "special_indent",
    "line_spacing_type",
    "text_alignment",
}
_PARAGRAPH_FLOAT_RULE_FIELDS = {
    "indent_before_chars",
    "indent_after_chars",
    "space_before_lines",
    "space_after_lines",
}
_PARAGRAPH_BOOL_RULE_FIELDS = {
    "adjust_right_indent_to_grid",
    "paragraph_align_to_grid",
    "widow_control",
    "keep_with_next",
    "keep_together",
    "page_break_before",
    "chinese_line_break_control",
    "allow_western_word_break",
    "allow_punctuation_overflow",
    "allow_line_start_punctuation_compress",
    "auto_space_chinese_western",
    "auto_space_chinese_number",
}
_PROTECTION_STRING_RULE_FIELDS = {
    "protected_page_ranges",
    "protected_pages_note",
}
_PROTECTION_BOOL_RULE_FIELDS = {
    "protect_selected_pages_enabled",
}
_STATUS_LABELS = {"pending": "待处理", "success": "成功", "failed": "失败", "skipped": "已跳过"}


@dataclass(frozen=True)
class UiFile:
    """Safe display model for a selected local file."""

    path: Path
    name: str
    size: int
    status: str


def main() -> None:
    """Render the Streamlit application."""
    _configure_logging()
    _init_state()
    st.set_page_config(page_title="本地文档格式工具", layout="wide")
    _render_header()

    left, middle, right = st.columns([1.15, 1.45, 1.25], gap="large")
    with left:
        _render_file_panel()
    with middle:
        _render_template_panel()
    with right:
        _render_result_panel()


def _configure_logging() -> None:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(
        filename=LOG_DIR / "app.log",
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(name)s %(message)s",
        force=True,
    )


def _init_state() -> None:
    defaults: dict[str, Any] = {
        "selected_files": [],
        "scan_results": {},
        "batch_report": None,
        "confirm_processing": False,
        "current_file": "",
        "template_json": "",
        "selected_template_file": "",
    }
    for key, value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = value


def _render_header() -> None:
    st.title("本地 Word 批量格式统一工具")
    st.caption(f"当前版本：{APP_VERSION}")
    st.info("所有文件仅在本地处理；原文件不会被覆盖。开始处理前会要求二次确认。")


def _render_file_panel() -> None:
    st.subheader("文档")
    uploaded_files = st.file_uploader(
        "上传多个 DOCX",
        type=["docx"],
        accept_multiple_files=True,
        help="上传文件会先保存到项目内临时目录，处理结束后清理。",
    )
    if uploaded_files:
        try:
            saved = _save_uploaded_files(uploaded_files)
            _merge_selected_files(saved)
        except Exception as exc:
            logging.exception("upload save failed")
            st.error(_friendly_error(str(exc)))
            saved = []
            return
        st.success(f"已添加 {len(saved)} 个上传文件")

    input_folder = st.text_input(
        "选择输入文件夹",
        value="",
        placeholder="输入包含 DOCX 的本地文件夹",
    )
    if st.button("从输入文件夹添加 DOCX", use_container_width=True):
        _add_files_from_folder(input_folder)

    output_folder = st.text_input(
        "选择输出文件夹",
        value="output",
        help="只能填写项目目录内的文件夹，例如 output 或 output/本次处理。",
    )
    _render_project_folder_hint(output_folder, DEFAULT_OUTPUT_DIR, "输出")
    reports_folder = st.text_input("报告文件夹", value="reports")
    _render_project_folder_hint(reports_folder, DEFAULT_REPORTS_DIR, "报告")

    st.session_state["output_folder"] = output_folder
    st.session_state["reports_folder"] = reports_folder

    _render_selected_files()
    col_a, col_b = st.columns(2)
    with col_a:
        if st.button("清空文件", use_container_width=True):
            st.session_state["selected_files"] = []
            st.session_state["scan_results"] = {}
    with col_b:
        if st.button("清理临时文件", use_container_width=True):
            _cleanup_uploads()
            st.success("临时上传文件已清理")


def _render_selected_files() -> None:
    files = _selected_ui_files()
    if not files:
        st.warning("尚未选择文档。")
        return
    st.write("已选择文件")
    for index, item in enumerate(files):
        row = st.columns([0.52, 0.22, 0.16, 0.1])
        row[0].write(item.name)
        row[1].write(_human_file_size(item.size))
        row[2].write(item.status)
        if row[3].button("删除", key=f"delete_file_{index}"):
            paths = list(st.session_state["selected_files"])
            paths.pop(index)
            st.session_state["selected_files"] = paths
            st.rerun()


def _render_template_panel() -> None:
    st.subheader("格式模板")
    manager = TemplateManager(TEMPLATE_DIR)
    template_files = _list_template_files()
    selected = st.selectbox("选择已有模板", template_files, index=0 if template_files else None)
    if selected and selected != st.session_state.get("selected_template_file"):
        template = manager.load(selected)
        st.session_state["template_json"] = json.dumps(
            template.model_dump(mode="json"),
            ensure_ascii=False,
            indent=2,
        )
        st.session_state["selected_template_file"] = selected

    col_a, col_b, col_c, col_d = st.columns(4)
    with col_a:
        if st.button("新建模板", use_container_width=True):
            template = FormatTemplate(name="新模板")
            st.session_state["template_json"] = json.dumps(
                template.model_dump(mode="json"),
                ensure_ascii=False,
                indent=2,
            )
    with col_b:
        if st.button("复制模板", use_container_width=True):
            _copy_current_template()
    with col_c:
        if st.button("保存模板", use_container_width=True):
            _save_current_template()
    with col_d:
        if st.button("删除模板", use_container_width=True):
            _delete_selected_template(selected)

    tabs = st.tabs(
        ["全文格式", "段落格式", "标题格式", "表格格式", "表尾特殊区域", "页面保护选项", "JSON"]
    )
    template = _template_from_state()
    _render_text_rule_editor(tabs[0], template)
    _render_paragraph_rule_editor(tabs[1], template)
    _render_heading_rule_editor(tabs[2], template)
    _render_table_rule_editor(tabs[3], template)
    _render_table_tail_editor(tabs[4], template)
    _render_protection_editor(tabs[5], template)
    with tabs[6]:
        st.session_state["template_json"] = st.text_area(
            "模板 JSON",
            value=st.session_state.get("template_json", ""),
            height=360,
            help="高级编辑入口；保存前会校验模板结构。",
        )


def _render_text_rule_editor(tab: Any, template: FormatTemplate) -> None:
    with tab:
        font_tab, spacing_tab = st.tabs(["字体", "字符间距"])
        with font_tab:
            st.markdown("**字体**")
            col_font, col_style, col_size = st.columns([1.4, 0.7, 0.7])
            with col_font:
                chinese_font = _render_font_selectbox(
                    "中文字体",
                    template.text.chinese_font.value,
                    _CHINESE_FONT_OPTIONS,
                    key="text_chinese_font",
                )
                english_font = _render_font_selectbox(
                    "西文字体",
                    template.text.english_font.value,
                    _WESTERN_FONT_OPTIONS,
                    key="text_english_font",
                )
            with col_style:
                font_style = st.selectbox(
                    "字形",
                    ["常规", "加粗", "倾斜", "加粗 倾斜"],
                    index=_option_index(
                        ["常规", "加粗", "倾斜", "加粗 倾斜"],
                        template.text.font_style.value,
                    ),
                    help="保存到模板；实际处理仍以加粗、倾斜独立选项为准。",
                )
            with col_size:
                font_size = _render_font_size_selectbox(
                    "字号",
                    template.text.font_size_pt.value,
                    key="text_font_size",
                )

            st.markdown("**复杂文种**")
            complex_font_col, complex_style_col, complex_size_col = st.columns([1.4, 0.7, 0.7])
            with complex_font_col:
                complex_font = _render_font_selectbox(
                    "复杂文种字体",
                    template.text.complex_font.value,
                    _CHINESE_FONT_OPTIONS,
                    key="text_complex_font",
                    help="保存到模板，第一版暂不实际处理复杂文种字体。",
                )
            with complex_style_col:
                complex_font_style = st.selectbox(
                    "复杂文种字形",
                    ["常规", "加粗", "倾斜", "加粗 倾斜"],
                    index=_option_index(
                        ["常规", "加粗", "倾斜", "加粗 倾斜"],
                        template.text.complex_font_style.value,
                    ),
                )
            with complex_size_col:
                complex_font_size = _render_font_size_selectbox(
                    "复杂文种字号",
                    template.text.complex_font_size_pt.value,
                    key="text_complex_font_size",
                )

            st.markdown("**所有文字**")
            color_col, underline_col, underline_color_col = st.columns(3)
            with color_col:
                font_color = st.text_input(
                    "字体颜色",
                    value=str(template.text.font_color.value),
                    help="保存到模板；建议填写 #000000 这类颜色值。",
                )
            with underline_col:
                underline_style = st.selectbox(
                    "下划线线型",
                    ["无", "单线"],
                    index=_option_index(["无", "单线"], template.text.underline_style.value),
                )
            with underline_color_col:
                underline_color = st.selectbox(
                    "下划线颜色",
                    ["自动", "黑色", "红色", "蓝色"],
                    index=_option_index(
                        ["自动", "黑色", "红色", "蓝色"],
                        template.text.underline_color.value,
                    ),
                )

            st.markdown("**效果**")
            effect_left, effect_right = st.columns(2)
            with effect_left:
                bold = st.checkbox("加粗", value=template.text.bold.value)
                italic = st.checkbox("倾斜", value=template.text.italic.value)
                strikethrough = st.checkbox("删除线", value=template.text.strikethrough.value)
                double_strikethrough = st.checkbox(
                    "双删除线",
                    value=template.text.double_strikethrough.value,
                )
            with effect_right:
                superscript = st.checkbox("上标", value=template.text.superscript.value)
                subscript = st.checkbox("下标", value=template.text.subscript.value)
                small_caps = st.checkbox("小型大写字母", value=template.text.small_caps.value)
                all_caps = st.checkbox("全部大写字母", value=template.text.all_caps.value)

            _render_text_preview(chinese_font, font_size, bold, italic)

        with spacing_tab:
            st.markdown("**字符间距**")
            scale_col, spacing_col, spacing_value_col = st.columns([1, 1, 1])
            with scale_col:
                character_scale_percent = st.number_input(
                    "缩放（%）",
                    min_value=1.0,
                    max_value=600.0,
                    value=float(template.text.character_scale_percent.value),
                    step=1.0,
                )
            with spacing_col:
                character_spacing_type = st.selectbox(
                    "间距",
                    ["标准", "紧缩", "加宽"],
                    index=_option_index(
                        ["标准", "紧缩", "加宽"],
                        template.text.character_spacing_type.value,
                    ),
                )
            with spacing_value_col:
                character_spacing_value_cm = st.number_input(
                    "值（厘米）",
                    value=float(template.text.character_spacing_value_cm.value),
                    step=0.1,
                )
            position_col, position_value_col, grid_col = st.columns([1, 1, 1.4])
            with position_col:
                character_position = st.selectbox(
                    "位置",
                    ["标准", "上升", "下降"],
                    index=_option_index(
                        ["标准", "上升", "下降"],
                        template.text.character_position.value,
                    ),
                )
            with position_value_col:
                character_position_value_cm = st.number_input(
                    "位置值（厘米）",
                    value=float(template.text.character_position_value_cm.value),
                    step=0.1,
                )
            with grid_col:
                character_align_to_grid = st.checkbox(
                    "如果定义了文档网格，则对齐网格",
                    value=template.text.character_align_to_grid.value,
                )
            _render_text_preview(template.text.chinese_font.value, template.text.font_size_pt.value)

        _apply_common_format_updates(
            template,
            {
                "text.chinese_font": chinese_font,
                "text.font_style": font_style,
                "text.english_font": english_font,
                "text.font_size_pt": font_size,
                "text.complex_font": complex_font,
                "text.complex_font_style": complex_font_style,
                "text.complex_font_size_pt": complex_font_size,
                "text.font_color": font_color,
                "text.underline_style": underline_style,
                "text.underline_color": underline_color,
                "text.bold": bold,
                "text.italic": italic,
                "text.strikethrough": strikethrough,
                "text.double_strikethrough": double_strikethrough,
                "text.superscript": superscript,
                "text.subscript": subscript,
                "text.small_caps": small_caps,
                "text.all_caps": all_caps,
                "text.character_scale_percent": character_scale_percent,
                "text.character_spacing_type": character_spacing_type,
                "text.character_spacing_value_cm": character_spacing_value_cm,
                "text.character_position": character_position,
                "text.character_position_value_cm": character_position_value_cm,
                "text.character_align_to_grid": character_align_to_grid,
            },
        )
        st.caption("表单会更新当前模板；点击“保存模板”后写入 JSON 文件。")


def _render_paragraph_rule_editor(tab: Any, template: FormatTemplate) -> None:
    with tab:
        indent_tab, page_tab = st.tabs(["缩进和间距", "换行和分页"])
        with indent_tab:
            st.markdown("**常规**")
            alignment_options = [value for value in Alignment if value is not Alignment.AUTO]
            current_alignment = template.paragraph.alignment.value
            general_left, general_right = st.columns(2)
            with general_left:
                alignment = st.selectbox(
                    "对齐方式",
                    alignment_options,
                    index=alignment_options.index(current_alignment)
                    if current_alignment in alignment_options
                    else 0,
                    format_func=_alignment_label,
                )
            with general_right:
                outline_level = st.selectbox(
                    "大纲级别",
                    ["正文", "1级", "2级", "3级", "4级", "5级", "6级", "7级", "8级", "9级"],
                    index=_option_index(
                        ["正文", "1级", "2级", "3级", "4级", "5级", "6级", "7级", "8级", "9级"],
                        template.paragraph.outline_level.value,
                    ),
                )

            st.markdown("**缩进**")
            indent_before_col, indent_after_col = st.columns(2)
            with indent_before_col:
                indent_before_chars = st.number_input(
                    "文本之前（字符）",
                    value=float(template.paragraph.indent_before_chars.value),
                    step=0.5,
                )
            with indent_after_col:
                indent_after_chars = st.number_input(
                    "文本之后（字符）",
                    value=float(template.paragraph.indent_after_chars.value),
                    step=0.5,
                )
            special_col, first_line_col = st.columns(2)
            with special_col:
                special_indent = st.selectbox(
                    "特殊格式",
                    ["无", "首行缩进"],
                    index=_option_index(
                        ["无", "首行缩进"],
                        template.paragraph.special_indent.value,
                    ),
                )
            with first_line_col:
                first_line_indent = st.number_input(
                    "度量值（字符）",
                    min_value=0.0,
                    max_value=8.0,
                    value=float(template.paragraph.first_line_indent_chars.value),
                    step=0.5,
                )
            adjust_right_indent_to_grid = st.checkbox(
                "如果定义了文档网格，则自动调整右缩进",
                value=template.paragraph.adjust_right_indent_to_grid.value,
            )

            st.markdown("**间距**")
            before_col, after_col = st.columns(2)
            with before_col:
                space_before_lines = st.number_input(
                    "段前（行）",
                    min_value=0.0,
                    max_value=20.0,
                    value=float(template.paragraph.space_before_lines.value),
                    step=0.5,
                )
            with after_col:
                space_after_lines = st.number_input(
                    "段后（行）",
                    min_value=0.0,
                    max_value=20.0,
                    value=float(template.paragraph.space_after_lines.value),
                    step=0.5,
                )
            line_type_col, line_value_col = st.columns(2)
            with line_type_col:
                line_spacing_type = st.selectbox(
                    "行距",
                    ["单倍行距", "多倍行距", "固定值", "最小值"],
                    index=_option_index(
                        ["单倍行距", "多倍行距", "固定值", "最小值"],
                        template.paragraph.line_spacing_type.value,
                    ),
                )
            with line_value_col:
                line_spacing = st.number_input(
                    "设置值（倍）",
                    min_value=0.5,
                    max_value=5.0,
                    value=float(template.paragraph.line_spacing.value),
                    step=0.1,
                )
            paragraph_align_to_grid = st.checkbox(
                "如果定义了文档网格，则与网格对齐",
                value=template.paragraph.paragraph_align_to_grid.value,
            )
            _render_paragraph_preview(alignment, line_spacing)

        with page_tab:
            st.markdown("**分页**")
            page_left, page_right = st.columns(2)
            with page_left:
                widow_control = st.checkbox(
                    "孤行控制",
                    value=template.paragraph.widow_control.value,
                )
                keep_together = st.checkbox(
                    "段中不分页",
                    value=template.paragraph.keep_together.value,
                )
            with page_right:
                keep_with_next = st.checkbox(
                    "与下段同页",
                    value=template.paragraph.keep_with_next.value,
                )
                page_break_before = st.checkbox(
                    "段前分页",
                    value=template.paragraph.page_break_before.value,
                )

            st.markdown("**换行**")
            line_left, line_right = st.columns(2)
            with line_left:
                chinese_line_break_control = st.checkbox(
                    "按中文习惯控制首尾字符",
                    value=template.paragraph.chinese_line_break_control.value,
                )
                allow_western_word_break = st.checkbox(
                    "允许西文在单词中间换行",
                    value=template.paragraph.allow_western_word_break.value,
                )
                allow_punctuation_overflow = st.checkbox(
                    "允许标点溢出边界",
                    value=template.paragraph.allow_punctuation_overflow.value,
                )
            with line_right:
                text_alignment = st.selectbox(
                    "文本对齐方式",
                    ["自动", "居中", "基线", "底端", "顶端"],
                    index=_option_index(
                        ["自动", "居中", "基线", "底端", "顶端"],
                        template.paragraph.text_alignment.value,
                    ),
                )

            st.markdown("**字符间距**")
            char_left, char_right = st.columns(2)
            with char_left:
                allow_line_start_punctuation_compress = st.checkbox(
                    "允许行首标点压缩",
                    value=template.paragraph.allow_line_start_punctuation_compress.value,
                )
            with char_right:
                auto_space_chinese_western = st.checkbox(
                    "自动调整中文与西文的间距",
                    value=template.paragraph.auto_space_chinese_western.value,
                )
                auto_space_chinese_number = st.checkbox(
                    "自动调整中文与数字的间距",
                    value=template.paragraph.auto_space_chinese_number.value,
                )
            _render_paragraph_preview(
                template.paragraph.alignment.value,
                template.paragraph.line_spacing.value,
            )

        _apply_common_format_updates(
            template,
            {
                "paragraph.alignment": alignment,
                "paragraph.outline_level": outline_level,
                "paragraph.indent_before_chars": indent_before_chars,
                "paragraph.indent_after_chars": indent_after_chars,
                "paragraph.special_indent": special_indent,
                "paragraph.first_line_indent_chars": first_line_indent,
                "paragraph.adjust_right_indent_to_grid": adjust_right_indent_to_grid,
                "paragraph.space_before_lines": space_before_lines,
                "paragraph.space_after_lines": space_after_lines,
                "paragraph.line_spacing_type": line_spacing_type,
                "paragraph.line_spacing": line_spacing,
                "paragraph.paragraph_align_to_grid": paragraph_align_to_grid,
                "paragraph.widow_control": widow_control,
                "paragraph.keep_together": keep_together,
                "paragraph.keep_with_next": keep_with_next,
                "paragraph.page_break_before": page_break_before,
                "paragraph.chinese_line_break_control": chinese_line_break_control,
                "paragraph.allow_western_word_break": allow_western_word_break,
                "paragraph.allow_punctuation_overflow": allow_punctuation_overflow,
                "paragraph.text_alignment": text_alignment,
                "paragraph.allow_line_start_punctuation_compress": (
                    allow_line_start_punctuation_compress
                ),
                "paragraph.auto_space_chinese_western": auto_space_chinese_western,
                "paragraph.auto_space_chinese_number": auto_space_chinese_number,
            },
        )


def _render_heading_rule_editor(tab: Any, template: FormatTemplate) -> None:
    with tab:
        enabled = st.checkbox("启用标题处理", value=template.heading.enabled.value)
        font = _render_font_selectbox(
            "标题字体",
            template.heading.font.value,
            _CHINESE_FONT_OPTIONS,
            key="heading_font",
        )
        font_size = _render_font_size_selectbox(
            "标题字号",
            template.heading.font_size_pt.value,
            key="heading_font_size",
        )
        bold = st.checkbox("标题加粗", value=template.heading.bold.value)
        alignment_options = [value for value in Alignment if value is not Alignment.AUTO]
        current_alignment = template.heading.alignment.value
        alignment = st.selectbox(
            "标题对齐",
            alignment_options,
            index=alignment_options.index(current_alignment)
            if current_alignment in alignment_options
            else 0,
            format_func=lambda value: value.value,
        )
        _apply_common_format_updates(
            template,
            {
                "heading.enabled": enabled,
                "heading.font": font,
                "heading.font_size_pt": font_size,
                "heading.bold": bold,
                "heading.alignment": alignment,
            },
        )


def _render_table_rule_editor(tab: Any, template: FormatTemplate) -> None:
    with tab:
        skip_all_table_formatting = st.checkbox(
            "正文中所有表格格式不调整",
            value=template.table.skip_all_table_formatting.value,
        )
        font = _render_font_selectbox(
            "表格字体",
            template.table.font.value,
            _CHINESE_FONT_OPTIONS,
            key="table_font",
        )
        font_size = _render_font_size_selectbox(
            "表格字号",
            template.table.font_size_pt.value,
            key="table_font_size",
        )
        horizontal_options = [value for value in Alignment if value is not Alignment.AUTO]
        current_horizontal = template.table.horizontal_alignment.value
        horizontal_alignment = st.selectbox(
            "表格水平对齐",
            horizontal_options,
            index=horizontal_options.index(current_horizontal)
            if current_horizontal in horizontal_options
            else 0,
            format_func=lambda value: value.value,
        )
        vertical_options = [
            value for value in VerticalAlignment if value is not VerticalAlignment.AUTO
        ]
        current_vertical = template.table.vertical_alignment.value
        vertical_alignment = st.selectbox(
            "表格垂直对齐",
            vertical_options,
            index=vertical_options.index(current_vertical)
            if current_vertical in vertical_options
            else 0,
            format_func=lambda value: value.value,
        )
        _apply_common_format_updates(
            template,
            {
                "table.skip_all_table_formatting": skip_all_table_formatting,
                "table.font": font,
                "table.font_size_pt": font_size,
                "table.horizontal_alignment": horizontal_alignment,
                "table.vertical_alignment": vertical_alignment,
            },
        )


def _render_table_tail_editor(tab: Any, template: FormatTemplate) -> None:
    with tab:
        enabled = st.checkbox("启用表尾特殊区域保护", value=template.table_tail.enabled.value)
        rows_to_check = st.number_input(
            "检查最后行数",
            min_value=1,
            max_value=20,
            value=int(template.table_tail.rows_to_check.value),
            step=1,
        )
        keywords = st.text_input(
            "跳过关键词（用逗号分隔）",
            value=",".join(template.table_tail.skip_keywords.value),
        )
        _apply_common_format_updates(
            template,
            {
                "table_tail.enabled": enabled,
                "table_tail.rows_to_check": rows_to_check,
                "table_tail.skip_keywords": [
                    keyword.strip() for keyword in keywords.split(",") if keyword.strip()
                ],
            },
        )


def _render_protection_editor(tab: Any, template: FormatTemplate) -> None:
    with tab:
        protection = template.protection
        st.write(f"保护页面方向：{_zh_bool(protection.protect_page_orientation.value)}")
        st.write(f"保护页边距：{_zh_bool(protection.protect_margins.value)}")
        st.write(f"保护页眉：{_zh_bool(protection.protect_header.value)}")
        st.write(f"保护页脚：{_zh_bool(protection.protect_footer.value)}")
        st.write(f"保护图片：{_zh_bool(protection.protect_images.value)}")
        st.divider()
        st.markdown("**指定页面保护**")
        selected_pages_enabled = st.checkbox(
            "启用指定页面保护",
            value=protection.protect_selected_pages_enabled.value,
            help="第一版仅保存此规则，暂不按真实页码跳过处理。",
        )
        protected_page_ranges = st.text_input(
            "保护页码/范围",
            value=protection.protected_page_ranges.value,
            placeholder="例如：1,3,5-7",
            help="支持逗号分隔页码和范围。由于 Word/WPS 分页会随环境变化，第一版暂不实际跳过处理。",
        )
        protected_pages_note = st.text_area(
            "保护说明",
            value=protection.protected_pages_note.value,
            height=80,
            placeholder="例如：封面、目录或签章页暂不调整",
        )
        try:
            parsed_pages = _parse_page_ranges(protected_page_ranges)
            if protected_page_ranges.strip():
                st.caption("已记录页面：" + "、".join(str(page) for page in parsed_pages))
        except ValueError as exc:
            st.error(str(exc))
        st.warning("提示：该选项当前只保存到模板，不会按真实页码跳过 Word 处理。")
        _apply_common_format_updates(
            template,
            {
                "protection.protect_selected_pages_enabled": selected_pages_enabled,
                "protection.protected_page_ranges": protected_page_ranges,
                "protection.protected_pages_note": protected_pages_note,
            },
        )


def _alignment_label(value: Alignment) -> str:
    labels = {
        Alignment.LEFT: "左对齐",
        Alignment.RIGHT: "右对齐",
        Alignment.CENTER: "居中对齐",
        Alignment.JUSTIFY: "两端对齐",
    }
    return labels.get(value, value.value)


def _option_index(options: list[str], current: object) -> int:
    current_text = str(current)
    return options.index(current_text) if current_text in options else 0


def _parse_page_ranges(value: str) -> list[int]:
    text = value.strip()
    if not text:
        return []
    pages: set[int] = set()
    for raw_part in text.split(","):
        part = raw_part.strip()
        if not part:
            msg = "页码范围格式无效，请使用例如 1,3,5-7 的格式。"
            raise ValueError(msg)
        if "-" in part:
            start_text, end_text = [item.strip() for item in part.split("-", maxsplit=1)]
            if not start_text.isdecimal() or not end_text.isdecimal():
                msg = "页码范围只能包含正整数。"
                raise ValueError(msg)
            start = int(start_text)
            end = int(end_text)
            if start < 1 or end < 1 or start > end:
                msg = "页码范围必须从 1 开始，且起始页不能大于结束页。"
                raise ValueError(msg)
            pages.update(range(start, end + 1))
        else:
            if not part.isdecimal():
                msg = "页码只能填写正整数。"
                raise ValueError(msg)
            page = int(part)
            if page < 1:
                msg = "页码必须从 1 开始。"
                raise ValueError(msg)
            pages.add(page)
    return sorted(pages)


def _font_size_label_from_pt(value: object) -> str:
    size = float(cast(str | int | float, value))
    for label, points in _FONT_SIZE_OPTIONS.items():
        if abs(points - size) < 0.01:
            return label
    return f"自定义 {size:g} pt"


def _font_size_pt_from_label(label: str) -> float:
    if label in _FONT_SIZE_OPTIONS:
        return _FONT_SIZE_OPTIONS[label]
    if label.startswith("自定义 ") and label.endswith(" pt"):
        return float(label.removeprefix("自定义 ").removesuffix(" pt"))
    msg = f"unknown font size label: {label}"
    raise ValueError(msg)


def _font_label_from_name(value: object, options: list[str]) -> str:
    font_name = str(value)
    return font_name if font_name in options else f"自定义：{font_name}"


def _font_name_from_label(label: str) -> str:
    return label.removeprefix("自定义：")


def _render_font_selectbox(
    label: str,
    value: object,
    options: list[str],
    *,
    key: str,
    help: str | None = None,
) -> str:
    selected_label = _font_label_from_name(value, options)
    select_options = list(options)
    if selected_label not in select_options:
        select_options.append(selected_label)
    selected = st.selectbox(
        label,
        select_options,
        index=select_options.index(selected_label),
        key=key,
        help=help,
    )
    return _font_name_from_label(selected)


def _render_font_size_selectbox(label: str, value: object, *, key: str) -> float:
    selected_label = _font_size_label_from_pt(value)
    options = list(_FONT_SIZE_OPTIONS)
    if selected_label not in options:
        options.append(selected_label)
    selected = st.selectbox(
        label,
        options,
        index=options.index(selected_label),
        key=key,
    )
    return _font_size_pt_from_label(selected)


def _render_text_preview(
    font_name: object,
    font_size: object,
    bold: bool = False,
    italic: bool = False,
) -> None:
    weight = "700" if bold else "400"
    style = "italic" if italic else "normal"
    safe_font = escape(str(font_name), quote=True)
    size = float(cast(str | int | float, font_size))
    st.markdown(
        f"""
        <div style="margin-top: .75rem; font-weight: 600;">预览</div>
        <div style="border: 1px solid #d7ded9; border-radius: 6px; padding: 14px 20px;
                    min-height: 56px; background: #ffffff; display: flex;
                    align-items: center; justify-content: center;">
            <span style="font-family: '{safe_font}', serif; font-size: {size}pt;
                         font-weight: {weight}; font-style: {style};">1</span>
        </div>
        """,
        unsafe_allow_html=True,
    )


def _render_paragraph_preview(alignment: Alignment, line_spacing: object) -> None:
    spacing = float(cast(str | int | float, line_spacing))
    align_css = {
        Alignment.LEFT: "left",
        Alignment.RIGHT: "right",
        Alignment.CENTER: "center",
        Alignment.JUSTIFY: "justify",
    }.get(alignment, "left")
    st.markdown(
        f"""
        <div style="margin-top: .75rem; font-weight: 600;">预览</div>
        <div style="border: 1px solid #d7ded9; border-radius: 6px; padding: 12px 18px;
                    min-height: 72px; background: #ffffff; font-size: 12px;
                    line-height: {spacing}; text-align: {align_css};">
            前一段落前一段落前一段落前一段落前一段落前一段落<br>
            1&nbsp;&nbsp;编辑目的
        </div>
        """,
        unsafe_allow_html=True,
    )


def _set_dynamic_rule_value(target: Any, field: str, value: object) -> bool:
    if (
        field in _TEXT_STRING_RULE_FIELDS
        or field in _PARAGRAPH_STRING_RULE_FIELDS
        or field in _PROTECTION_STRING_RULE_FIELDS
    ):
        setattr(target, field, RuleValue(mode=RuleMode.MODIFY, value=str(value)))
        return True
    if field in _TEXT_FLOAT_RULE_FIELDS or field in _PARAGRAPH_FLOAT_RULE_FIELDS:
        setattr(
            target,
            field,
            RuleValue(mode=RuleMode.MODIFY, value=float(cast(str | int | float, value))),
        )
        return True
    if (
        field in _TEXT_BOOL_RULE_FIELDS
        or field in _PARAGRAPH_BOOL_RULE_FIELDS
        or field in _PROTECTION_BOOL_RULE_FIELDS
    ):
        setattr(target, field, RuleValue(mode=RuleMode.MODIFY, value=bool(value)))
        return True
    return False


def _apply_common_format_updates(
    template: FormatTemplate,
    updates: dict[str, object],
    *,
    sync_state: bool = True,
) -> None:
    """Apply safe first-version UI fields to the active template."""
    for field, value in updates.items():
        if field.startswith("text.") and _set_dynamic_rule_value(
            template.text,
            field.removeprefix("text."),
            value,
        ):
            continue
        if field.startswith("paragraph.") and _set_dynamic_rule_value(
            template.paragraph,
            field.removeprefix("paragraph."),
            value,
        ):
            continue
        if field.startswith("protection.") and _set_dynamic_rule_value(
            template.protection,
            field.removeprefix("protection."),
            value,
        ):
            continue
        if field == "text.chinese_font":
            template.text.chinese_font = RuleValue(mode=RuleMode.MODIFY, value=str(value))
        elif field == "text.english_font":
            template.text.english_font = RuleValue(mode=RuleMode.MODIFY, value=str(value))
        elif field == "text.font_size_pt":
            template.text.font_size_pt = RuleValue(
                mode=RuleMode.MODIFY,
                value=float(cast(str | int | float, value)),
            )
        elif field == "text.bold":
            template.text.bold = RuleValue(mode=RuleMode.MODIFY, value=bool(value))
        elif field == "paragraph.alignment":
            template.paragraph.alignment = RuleValue(
                mode=RuleMode.MODIFY,
                value=cast(Alignment, value),
            )
        elif field == "paragraph.first_line_indent_chars":
            template.paragraph.first_line_indent_chars = RuleValue(
                mode=RuleMode.MODIFY,
                value=float(cast(str | int | float, value)),
            )
        elif field == "paragraph.line_spacing":
            template.paragraph.line_spacing = RuleValue(
                mode=RuleMode.MODIFY,
                value=float(cast(str | int | float, value)),
            )
        elif field == "heading.enabled":
            template.heading.enabled = RuleValue(mode=RuleMode.MODIFY, value=bool(value))
        elif field == "heading.font":
            template.heading.font = RuleValue(mode=RuleMode.MODIFY, value=str(value))
        elif field == "heading.font_size_pt":
            template.heading.font_size_pt = RuleValue(
                mode=RuleMode.MODIFY,
                value=float(cast(str | int | float, value)),
            )
        elif field == "heading.bold":
            template.heading.bold = RuleValue(mode=RuleMode.MODIFY, value=bool(value))
        elif field == "heading.alignment":
            template.heading.alignment = RuleValue(
                mode=RuleMode.MODIFY,
                value=cast(Alignment, value),
            )
        elif field == "table.font":
            template.table.font = RuleValue(mode=RuleMode.MODIFY, value=str(value))
        elif field == "table.skip_all_table_formatting":
            template.table.skip_all_table_formatting = RuleValue(
                mode=RuleMode.MODIFY,
                value=bool(value),
            )
        elif field == "table.font_size_pt":
            template.table.font_size_pt = RuleValue(
                mode=RuleMode.MODIFY,
                value=float(cast(str | int | float, value)),
            )
        elif field == "table.horizontal_alignment":
            template.table.horizontal_alignment = RuleValue(
                mode=RuleMode.MODIFY,
                value=cast(Alignment, value),
            )
        elif field == "table.vertical_alignment":
            template.table.vertical_alignment = RuleValue(
                mode=RuleMode.MODIFY,
                value=cast(VerticalAlignment, value),
            )
        elif field == "table_tail.enabled":
            template.table_tail.enabled = RuleValue(mode=RuleMode.MODIFY, value=bool(value))
        elif field == "table_tail.rows_to_check":
            template.table_tail.rows_to_check = RuleValue(
                mode=RuleMode.MODIFY,
                value=int(cast(str | int | float, value)),
            )
        elif field == "table_tail.skip_keywords":
            keywords = [str(keyword) for keyword in value] if isinstance(value, list) else []
            template.table_tail.skip_keywords = RuleValue(mode=RuleMode.MODIFY, value=keywords)
    if sync_state:
        _set_template_state(template)


def _set_template_state(template: FormatTemplate) -> None:
    st.session_state["template_json"] = json.dumps(
        template.model_dump(mode="json"),
        ensure_ascii=False,
        indent=2,
    )


def _render_result_panel() -> None:
    st.subheader("扫描与处理")
    selected_paths = [Path(value) for value in st.session_state["selected_files"]]
    template = _template_from_state()

    if st.button("扫描文档", type="primary", use_container_width=True):
        _scan_selected_files(selected_paths)

    _render_scan_results()
    st.divider()
    st.warning("开始处理前请确认：原文件不会被覆盖，输出将写入你选择的输出文件夹。")
    st.session_state["confirm_processing"] = st.checkbox(
        "我已确认开始处理",
        value=st.session_state["confirm_processing"],
    )
    if st.button("开始处理", type="primary", use_container_width=True):
        if not st.session_state["confirm_processing"]:
            st.error("请先勾选二次确认。")
        else:
            _run_batch(selected_paths, template)

    _render_batch_result()


def _render_scan_results() -> None:
    scan_results: dict[str, Any] = st.session_state["scan_results"]
    if not scan_results:
        st.info("扫描后将在这里显示风险提示和预计修改内容。")
        return
    for name, result in scan_results.items():
        display_name = result.get("display_name", name)
        with st.expander(display_name, expanded=False):
            if result["status"] == "failed":
                st.error(result["message"])
                continue
            st.write(f"段落：{result['paragraph_count']}，表格：{result['table_count']}")
            st.write(f"图片：{result['image_count']}，分节：{result['section_count']}")
            st.write(f"预计可修改文字数：{result['modifiable_text_count_estimate']}")
            st.write(f"预计可修改表格单元格：{result['modifiable_table_cell_count_estimate']}")
            warnings = result.get("risk_warnings", [])
            if warnings:
                st.warning("风险提示：" + "；".join(warnings))
            else:
                st.success("未发现明显风险。")


def _render_batch_result() -> None:
    report: BatchSummaryReport | None = st.session_state.get("batch_report")
    if report is None:
        return
    st.metric("成功", report.success_count)
    st.metric("失败", report.failure_count)
    st.metric("跳过", report.skipped_count)
    if st.session_state.get("current_file"):
        st.write("当前处理文件：" + str(st.session_state["current_file"]))

    st.write("处理结果")
    for item in report.files:
        with st.expander(f"{item.original_file_name} - {_zh_status(item.status)}"):
            st.write(f"输出文件：{item.output_file_name or '无'}")
            st.write(f"完整性检查：{'通过' if item.integrity_passed else '未通过或未执行'}")
            if item.failure_reason:
                st.error("失败原因：" + _friendly_error(item.failure_reason))
            if item.output_path and Path(item.output_path).exists():
                with Path(item.output_path).open("rb") as file:
                    st.download_button(
                        "下载处理结果",
                        data=file,
                        file_name=Path(item.output_path).name,
                        key=f"download_{item.output_file_name}",
                    )

    zip_path = _zip_outputs(report)
    if zip_path is not None:
        with zip_path.open("rb") as file:
            st.download_button("下载全部输出 ZIP", data=file, file_name=zip_path.name)
    _render_report_downloads(report)
    if st.button("查看处理报告", use_container_width=True):
        st.info("报告已生成，可在下方下载。")
    if st.button("打开输出目录", use_container_width=True):
        st.info("为避免页面执行系统命令，请在资源管理器中打开你选择的输出文件夹。")


def _render_report_downloads(report: BatchSummaryReport) -> None:
    for label, path_text in [
        ("下载 JSON 报告", report.json_report_path),
        ("下载 CSV 汇总", report.csv_report_path),
        ("下载 Markdown 报告", report.markdown_report_path),
    ]:
        path = Path(path_text)
        if path.exists():
            with path.open("rb") as file:
                st.download_button(label, data=file, file_name=path.name)


def _upload_target_for(filename: str, data: bytes) -> Path:
    safe_name = Path(filename).name
    base = (UPLOAD_DIR / safe_name).resolve(strict=False)
    _assert_project_child(base)
    stem = base.stem
    suffix = base.suffix
    digest = sha256(data).hexdigest()
    index = 0
    while True:
        candidate = base if index == 0 else base.with_name(f"{stem}({index}){suffix}")
        if not candidate.exists():
            return candidate
        if sha256(candidate.read_bytes()).hexdigest() == digest:
            return candidate
        index += 1


def _save_uploaded_files(uploaded_files: list[Any]) -> list[Path]:
    UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
    saved: list[Path] = []
    total_size = 0
    for uploaded in uploaded_files:
        size = int(getattr(uploaded, "size", 0))
        total_size += size
        if size > MAX_UPLOAD_FILE_SIZE or total_size > MAX_UPLOAD_TOTAL_SIZE:
            msg = "uploaded files exceed the local safety size limit"
            raise ValueError(msg)
        data = bytes(uploaded.getbuffer())
        target = _upload_target_for(Path(uploaded.name).name, data)
        if not target.exists():
            target.write_bytes(data)
        saved.append(target)
    return saved


def _path_key(path: Path) -> str:
    return str(path.resolve(strict=False)).casefold()


def _dedupe_paths(paths: list[Path]) -> list[Path]:
    unique_paths: list[Path] = []
    seen: set[str] = set()
    for path in paths:
        key = _path_key(path)
        if key in seen:
            continue
        seen.add(key)
        unique_paths.append(path)
    return unique_paths


def _merge_selected_files(paths: list[Path]) -> None:
    existing_paths = [Path(value) for value in st.session_state["selected_files"]]
    merged = _dedupe_paths([*existing_paths, *paths])
    st.session_state["selected_files"] = [str(path) for path in merged]


def _add_files_from_folder(folder_text: str) -> None:
    try:
        folder = _resolve_user_folder(folder_text, PROJECT_ROOT / "input")
        if not folder.exists() or not folder.is_dir():
            st.error("输入文件夹不存在或不可读取。")
            return
        paths = sorted(path for path in folder.glob("*.docx") if not path.name.startswith("~$"))
        _merge_selected_files(paths)
        st.success(f"已添加 {len(paths)} 个 DOCX 文件")
    except Exception as exc:
        logging.exception("failed to add files from folder")
        st.error(_friendly_error(str(exc)))


def _scan_selected_files(paths: list[Path]) -> None:
    paths = _dedupe_paths(paths)
    if not paths:
        st.error("请先选择文档。")
        return
    results: dict[str, Any] = {}
    for path in paths:
        try:
            scan_result = scan_document(path)
            if isinstance(scan_result, DocumentScanFailure):
                results[_path_key(path)] = {
                    "status": "failed",
                    "display_name": path.name,
                    "message": scan_result.error.message,
                }
            else:
                results[_path_key(path)] = {
                    "status": "success",
                    "display_name": path.name,
                    **scan_result.model_dump(mode="json"),
                }
        except Exception as exc:
            logging.exception("scan failed")
            results[_path_key(path)] = {
                "status": "failed",
                "display_name": path.name,
                "message": _friendly_error(str(exc)),
            }
    st.session_state["scan_results"] = results


def _run_batch(paths: list[Path], template: FormatTemplate) -> None:
    paths = _dedupe_paths(paths)
    if not paths:
        st.error("请先选择文档。")
        return
    output_dir = _resolve_user_folder(st.session_state.get("output_folder"), DEFAULT_OUTPUT_DIR)
    reports_dir = _resolve_user_folder(st.session_state.get("reports_folder"), DEFAULT_REPORTS_DIR)
    progress = st.progress(0)
    total = len(paths)
    completed = 0

    def on_progress(item: Any) -> None:
        nonlocal completed
        completed += 1
        st.session_state["current_file"] = item.original_file_name
        progress.progress(min(completed / total, 1.0))

    try:
        report = process_batch(
            paths,
            template,
            DEFAULT_BACKUP_DIR,
            output_dir,
            reports_dir,
            progress_callback=on_progress,
        )
        st.session_state["batch_report"] = report
        _cleanup_uploads()
        st.success("批量处理完成。")
    except Exception as exc:
        logging.exception("batch processing failed")
        st.error(_friendly_error(str(exc)))


def _selected_ui_files() -> list[UiFile]:
    files: list[UiFile] = []
    selected_paths = _dedupe_paths([Path(value) for value in st.session_state["selected_files"]])
    st.session_state["selected_files"] = [str(path) for path in selected_paths]
    for path in selected_paths:
        status = "待处理" if path.exists() else "不存在"
        size = path.stat().st_size if path.exists() else 0
        files.append(UiFile(path=path, name=path.name, size=size, status=status))
    return files


def _list_template_files() -> list[str]:
    TEMPLATE_DIR.mkdir(parents=True, exist_ok=True)
    return sorted(path.name for path in TEMPLATE_DIR.glob("*.json"))


def _template_from_state() -> FormatTemplate:
    text = st.session_state.get("template_json") or ""
    if not text:
        files = _list_template_files()
        if files:
            template = TemplateManager(TEMPLATE_DIR).load(files[0])
            st.session_state["template_json"] = json.dumps(
                template.model_dump(mode="json"),
                ensure_ascii=False,
                indent=2,
            )
            return template
        return FormatTemplate()
    try:
        return FormatTemplate.model_validate(json.loads(text))
    except (json.JSONDecodeError, ValidationError) as exc:
        st.error("模板内容无效，请检查 JSON。")
        logging.exception("invalid template json")
        raise exc


def _save_current_template() -> None:
    try:
        template = _template_from_state()
        TemplateManager(TEMPLATE_DIR).save(template)
        st.success("模板已保存")
    except Exception as exc:
        logging.exception("template save failed")
        st.error(_friendly_error(str(exc)))


def _copy_current_template() -> None:
    try:
        template = _template_from_state()
        template.name = f"{template.name}_副本"
        st.session_state["template_json"] = json.dumps(
            template.model_dump(mode="json"),
            ensure_ascii=False,
            indent=2,
        )
        st.success("已复制为新模板，请保存。")
    except Exception as exc:
        logging.exception("template copy failed")
        st.error(_friendly_error(str(exc)))


def _delete_selected_template(selected: str | None) -> None:
    if not selected:
        st.error("没有可删除的模板。")
        return
    try:
        TemplateManager(TEMPLATE_DIR).delete(selected)
        st.success("模板已删除，已保留版本备份")
    except Exception as exc:
        logging.exception("template delete failed")
        st.error(_friendly_error(str(exc)))


def _zip_outputs(report: BatchSummaryReport) -> Path | None:
    output_paths = [Path(item.output_path) for item in report.files if item.output_path]
    output_paths = [path for path in output_paths if path.exists()]
    if not output_paths:
        return None
    RUNTIME_DIR.mkdir(parents=True, exist_ok=True)
    zip_path = RUNTIME_DIR / f"outputs_{report.batch_id}.zip"
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for path in output_paths:
            archive.write(path, arcname=path.name)
    return zip_path


def _cleanup_uploads() -> None:
    if UPLOAD_DIR.exists():
        _assert_project_child(UPLOAD_DIR)
        shutil.rmtree(UPLOAD_DIR, ignore_errors=True)
    UPLOAD_DIR.mkdir(parents=True, exist_ok=True)


def _human_file_size(size: int) -> str:
    if size < 1024:
        return f"{size} B"
    if size < 1024 * 1024:
        return f"{size / 1024:.1f} KB"
    return f"{size / 1024 / 1024:.1f} MB"


def _render_project_folder_hint(value: object, default: Path, label: str) -> None:
    try:
        resolved = _resolve_user_folder(value, default)
        st.caption(f"{label}目录：{resolved.relative_to(PROJECT_ROOT)}")
    except ValueError:
        st.error(f"{label}目录必须位于项目目录内。")


def _resolve_user_folder(value: object, default: Path) -> Path:
    text = str(value or "").strip()
    if not text:
        return _assert_project_child(default)
    path = Path(text)
    if path.is_absolute():
        return _assert_project_child(path)
    return _assert_project_child(PROJECT_ROOT / path)


def _assert_project_child(path: Path) -> Path:
    resolved = path.resolve(strict=False)
    try:
        resolved.relative_to(PROJECT_ROOT)
    except ValueError as exc:
        msg = "path must stay inside the project directory"
        raise ValueError(msg) from exc
    return resolved


def _friendly_error(message: str) -> str:
    if "PermissionError" in message or "denied" in message:
        return "文件可能正在被占用，或输出目录不可写。请关闭 Word 后重试。"
    if "zip" in message.lower():
        return "文件不是有效的 DOCX，或文档结构已损坏。"
    if "does not exist" in message:
        return "文件不存在，请重新选择。"
    if "path traversal" in message.lower() or "outside" in message.lower():
        return "文件路径不安全，必须位于项目受控目录内。"
    if "high-risk" in message.lower() or "scan-only" in message.lower():
        return "检测到复杂对象，为保护文档，当前仅允许扫描。"
    return message or "处理失败，请查看日志。"


def _zh_status(value: str) -> str:
    """Return a Chinese processing-status label for the UI."""
    return _STATUS_LABELS.get(value, "未知状态")


def _zh_bool(value: bool) -> str:
    """Avoid showing Python boolean literals in the UI."""
    return "是" if value else "否"


if __name__ == "__main__":
    main()
