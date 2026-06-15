"""Streamlit entry point for the local Word format batch tool."""

from __future__ import annotations

import streamlit as st


def main() -> None:
    """Render the placeholder application shell."""
    st.set_page_config(page_title="本地文档格式工具", layout="wide")
    st.title("本地文档格式工具")
    st.info("项目已初始化。后续版本将在这里提供批量 Word 格式统一功能。")


if __name__ == "__main__":
    main()
