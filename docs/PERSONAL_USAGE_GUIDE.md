# Personal Usage Guide

This guide is for local personal use of v0.1.0.

## Safe Daily Workflow

1. Copy the Word documents you want to test into `input/` or another project subfolder.
2. Start the tool with `启动文档格式工具.bat`.
3. Open `http://127.0.0.1:8501` if the browser does not open automatically.
4. Add `.docx` files by upload or by entering a project-internal folder path.
5. Select a template, or edit the template JSON conservatively.
6. Click scan first and review risk warnings.
7. Confirm processing only after scanning.
8. Process documents.
9. Open the generated output copies in `output/`.
10. Review the reports in `reports/`.

## File Safety Rules

- Do not process the only copy of an important document.
- Keep source files outside `output/`.
- The tool writes outputs with `_已调整` and automatic numbering.
- Backups are written before processing.
- The UI only accepts input, output, and report folders inside the project directory.
- Temporary Word files starting with `~$` are skipped.

## What To Check Manually

Open the output file in Word or WPS and inspect:

- First page layout.
- Headers and footers.
- Page orientation and margins.
- Tables with merged cells.
- Signature and approval rows at the end of tables.
- Pictures, seals, and logos.
- Table of contents.
- Text boxes.
- Underlined fill-in areas.

## When To Stop

Do not continue using an output if:

- The report says integrity failed.
- The output file cannot open.
- Pictures, headers, footers, sections, or tables look wrong.
- A signature area was changed unexpectedly.

## Recommended First Batch Size

Use 1 to 3 copied documents for the first few runs. Increase batch size only after outputs pass manual review.
