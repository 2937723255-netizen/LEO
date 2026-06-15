# 本地文档格式工具

这是一个仅供个人使用的 Windows 本地 Word 批量格式统一工具。

当前仓库处于初始化阶段，只包含项目骨架、依赖配置、基础模板和质量检查配置。后续功能将逐步实现：

- 批量选择 `.docx` 文件。
- 统一正文、标题和表格格式。
- 清理表格单元格中的多余空行和换行。
- 保留表格末尾签字区域。
- 自动备份，不覆盖原文件。
- 输出处理报告和处理后的 Word 文件。

## 运行方式

```powershell
.\scripts\start.ps1
```

或双击：

```text
scripts\start.bat
```

## 开发检查

```powershell
.\.venv\Scripts\python -m pytest
.\.venv\Scripts\python -m ruff check .
.\.venv\Scripts\python -m mypy
```
