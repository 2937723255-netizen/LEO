# Changelog

## v0.1.0 - 2026-06-16

### Added

- Streamlit local web UI for selecting, scanning, and batch-processing `.docx` files.
- Pydantic-based formatting template models and JSON template loading/saving.
- Word document scanner for paragraphs, headings, tables, images, headers, footers, sections, comments, revisions, table of contents, text boxes, and risk warnings.
- Batch processing flow with validation, backup, output naming, reports, and ZIP packaging.
- Text, paragraph, heading, and table formatting modules.
- Table cell cleanup with special tail/signature-area skipping.
- Integrity fingerprint checks for page setup, sections, headers, footers, images, tables, merged cells, paragraphs, text count, relationships, and media files.
- Windows one-click scripts for installing dependencies, checking environment, running tests, and launching the app.
- README, personal usage guide, and final acceptance report.

### Security And Safety

- Original files are never overwritten by the processing flow.
- UI input/output/report folders are constrained to the project directory.
- Batch temporary directories are sanitized and cleaned only inside the output directory.
- Failed-output cleanup requires an explicit safe output directory.
- Media and relationship files are compared with integrity fingerprints.
- Single-file failures are isolated and do not stop the batch.

### Validation

- `pytest -v`: 102 tests passed.
- `ruff check .`: passed.
- `mypy .`: passed.
- Real WPS `.docx` sample passed processing and integrity checks.

### Known Limits

- First version supports `.docx` only.
- The UI only allows project-directory input/output/report paths.
- Encrypted Word documents are not processed.
- Text inside text boxes, SmartArt, and complex fields is not guaranteed to be modified.
- Real samples still need broader coverage for landscape pages, multiple sections, comments, revisions, nested tables, and Microsoft Word-created documents.
