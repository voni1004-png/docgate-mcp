---
name: docgate
description: Visually QA AI-generated PPTX, DOCX, XLSX, PDF and HTML files with real rendering engines; get a pass/fail gate, defect coordinates and small defect crops instead of full-page screenshots.
---

## Install / run

- MCP server (stdio), instant from GitHub: `uvx --from git+https://github.com/voni1004-png/docgate-mcp.git docgate-mcp`
- CLI: `uvx --from git+https://github.com/voni1004-png/docgate-mcp.git docgate --help`
- After PyPI release: `uvx docgate-mcp`

# DocGate

Use DocGate before delivering a generated or edited document.

## Tool selection

1. Slides, documents, PDFs, HTML pages: call `docgate_lint(file_path)`.
2. Excel workbooks: call `docgate_inspect_xlsx(file_path)` for formula errors, `###`, circular references and SUM problems. Call `docgate_lint` as well only if the printed layout matters.
3. User only wants a PDF export: call `docgate_render_pdf(file_path)`.
4. Unsure about mode or limits: call `docgate_check_credits()`.

## Fix loop

1. Always read `issues`, both `error` and `warning`. If `gate_passed` is false, fix the `error` items first. Even when `gate_passed` is true, report relevant warnings (`blank_page`, `low_contrast`, `margin_overflow`, `#N/A`), especially if the user asked about them.
2. Open only the PNG files in `defect_crops[].path` if you need to see the defect. Do not screenshot full pages.
3. Apply each `fix_hint` to the source document (move/resize boxes, shorten text, fix formulas at `sheet`!`cell`).
4. Run the same tool again. Stop when `gate_passed` is true, or after 3 rounds report the remaining issues.
5. Warnings do not fail the gate, but still report them (see step 1).
6. JSON only, no PNG crops: pass `max_crops=0` to `docgate_lint`.

## Inputs

Pass absolute local paths. URLs, UNC paths and symlinks are rejected. Outputs go to `<source folder>/docgate_output` unless `output_dir` is given.
