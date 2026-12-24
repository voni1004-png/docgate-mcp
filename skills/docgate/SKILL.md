---
name: docgate
description: Visually QA AI-generated PPTX, DOCX, XLSX, PDF and HTML files with real rendering engines; get a pass/fail gate, defect coordinates and small defect crops instead of full-page screenshots. Use after generating or editing a document and before delivering it.
---

# DocGate

DocGate renders a local document with a real engine (LibreOffice for PPTX/DOCX/XLSX, WeasyPrint for HTML, native for PDF) and reports layout defects deterministically: text cut off at the edge, overlapping text, blank pages/slides, missing-font glyphs, very low contrast, and Excel formula errors. It never modifies the input.

## Install / run

- MCP server (stdio), instant from GitHub: `uvx --from git+https://github.com/voni1004-png/docgate-mcp.git docgate-mcp`
- CLI: `uvx --from git+https://github.com/voni1004-png/docgate-mcp.git docgate lint <file>`
- After PyPI release: `uvx docgate-mcp` (server) / `uvx --from docgate-mcp docgate lint <file>` (CLI)
- PPTX/DOCX/XLSX need LibreOffice (`soffice`) installed. `docgate_check_credits` reports which engines are available.

## When to use

- You (or another tool) just created or edited a .pptx, .docx, .pdf, .html or .xlsx and it will be delivered or shown to someone.
- The user asks whether a document "looks broken", has overlapping or cut-off text, blank pages, or spreadsheet errors.
- A CI job should fail when generated documents have layout errors (`docgate lint` exits 1 when `gate_passed` is false).

## Tool selection

1. Slides, documents, PDFs, HTML pages: call `docgate_lint(file_path)`.
2. Excel workbooks: call `docgate_inspect_xlsx(file_path)` for formula errors, `###`, circular references and SUM problems. Call `docgate_lint` as well only if the printed layout matters.
3. User only wants a PDF export: call `docgate_render_pdf(file_path)`. It does not lint; follow with `docgate_lint` if QA is needed.
4. Unsure about mode, engines or limits: call `docgate_check_credits()`.

## Reading the result

- `gate_passed`: true when there are no `error` issues. Warnings (`blank_page`, `low_contrast`, `margin_overflow`, `off_page_object`, `#N/A`) do not fail the gate.
- `issues[]`: each has `code`, `severity`, `page` (1-based) or `sheet` + `cell`, `bbox` in PDF points (visual/layout issues only; spreadsheet issues use `sheet` + `cell`), `detail` and `fix_hint`.
- `defect_crops[]`: PNG paths around the defects only. Blank pages get no crop.
- Errors from bad input come back as `{"ok": false, "error": "<code>", "message": ..., "hint": ...}`, e.g. `file_not_found`, `unsupported_format`, `path_not_allowed`, `encrypted_file`.

## Fix loop

1. Always read `issues`, both `error` and `warning`. If `gate_passed` is false, fix the `error` items first. Even when `gate_passed` is true, report relevant warnings, especially if the user asked about them.
2. Open only the PNG files in `defect_crops[].path` if you need to see the defect. Do not screenshot full pages.
3. Apply each `fix_hint` to the source document (move/resize boxes, shorten text, fix formulas at `sheet`!`cell`). DocGate itself does not edit files.
4. Run the same tool again. Stop when `gate_passed` is true, or after 3 rounds report the remaining issues.
5. JSON only, no PNG crops: pass `max_crops=0` to `docgate_lint`.

## Inputs and limits

Pass absolute local paths. URLs, UNC paths and symlinks are rejected. Outputs go to `<source folder>/docgate_output` unless `output_dir` is given. Supported: .pptx, .docx, .xlsx, .pdf, .html, .htm (not legacy .ppt/.doc/.xls, macro files or password-protected files). Limits: 50 MB and 100 pages per file by default.
