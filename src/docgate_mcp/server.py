"""DocGate MCP server (stdio) built on the official MCP Python SDK (FastMCP).

Four agent-facing tools:
  docgate_lint, docgate_render_pdf, docgate_inspect_xlsx, docgate_check_credits

All analysis runs locally and offline; no API key is needed.
"""
from __future__ import annotations

import logging
import sys
from typing import Annotated, Any

from mcp.server.fastmcp import FastMCP
from mcp.types import ToolAnnotations
from pydantic import Field

from . import __version__, engine

logging.basicConfig(level=logging.WARNING, stream=sys.stderr)
log = logging.getLogger("docgate_mcp")

mcp = FastMCP(
    "docgate",
    instructions=(
        "DocGate visually QA-checks AI-generated documents. Use docgate_lint for PPTX/DOCX/PDF/HTML (and XLSX layout), "
        "docgate_inspect_xlsx for Excel formula errors, ### overflow and SUM problems, and docgate_render_pdf to produce "
        "a delivery PDF. docgate_lint returns gate_passed plus defect crop PNGs: look at the crops instead of "
        "full-page screenshots. Everything runs locally; inputs are never modified."
    ),
)
try:
    mcp._mcp_server.version = __version__
except Exception:
    pass


def _err(e: Exception) -> dict:
    if isinstance(e, engine.DocGateError):
        out = {"ok": False, "error": e.code, "message": e.message}
        if e.hint:
            out["hint"] = e.hint
        return out
    if isinstance(e, FileNotFoundError):
        return {"ok": False, "error": "file_not_found", "message": "A file needed for processing was not found.",
                "hint": "Check that file_path and output_dir still exist, then retry."}
    if isinstance(e, PermissionError):
        return {"ok": False, "error": "permission_denied", "message": "Permission denied while reading or writing a file.",
                "hint": "Check file and folder permissions, or choose a writable output_dir."}
    log.exception("unexpected error")
    return {"ok": False, "error": "internal_error", "message": f"{type(e).__name__}: processing failed.",
            "hint": "Retry once; if it persists, check that LibreOffice is installed and the file is valid."}


def do_lint(file_path: str, output_dir: str | None = None, max_crops: int = 8, safe_margin_pt: float | None = None,
            check_contrast: bool = True) -> dict:
    try:
        return engine.lint(file_path, output_dir=output_dir, max_crops=max_crops, safe_margin_pt=safe_margin_pt,
                           check_contrast=check_contrast)
    except Exception as e:
        return _err(e)


def do_render_pdf(file_path: str, output_dir: str | None = None) -> dict:
    try:
        return engine.render_pdf(file_path, output_dir=output_dir)
    except Exception as e:
        return _err(e)


def do_inspect_xlsx(file_path: str) -> dict:
    try:
        return engine.inspect_xlsx(file_path)
    except Exception as e:
        return _err(e)


def do_check_credits() -> dict:
    import os
    key = os.environ.get("DOCGATE_API_KEY", "").strip()
    return {
        "ok": True,
        "mode": "cloud_credits" if key else "local_free",
        "api_key_configured": bool(key),
        "engines": engine.engine_status(),
        "free_local_capabilities": ["docgate_lint", "docgate_render_pdf", "docgate_inspect_xlsx"],
        "planned_cloud_pricing": {"free": "30 documents/month", "starter": "$19/month for 400 documents",
                                  "growth": "$79/month for 2,000 documents", "payg": "$0.05/document"},
        "limits": {"max_file_mb": engine.MAX_FILE_BYTES // (1024 * 1024), "max_pages": engine.MAX_PAGES},
        "allowed_dirs_enforced": engine.allowed_roots() is not None,
        "message": ("DOCGATE_API_KEY is configured, but the hosted cloud service is not connected in this version; "
                    "all tools still run locally for free. The key itself is never returned." if key else
                    "Running in free local mode: lint, PDF rendering and Excel audit are unlimited and offline. "
                    "DOCGATE_API_KEY is only for the planned hosted cloud service."),
    }


FileArg = Annotated[str, Field(description="Path to a local document file (absolute path recommended). "
                                           "Supported: .pptx, .docx, .xlsx, .pdf, .html, .htm. URLs are not accepted.")]
OutArg = Annotated[str | None, Field(description="Folder for outputs (defect crop PNGs or rendered PDF). "
                                                 "Default: <source folder>/docgate_output (or DOCGATE_OUTPUT_DIR).")]


@mcp.tool(annotations=ToolAnnotations(readOnlyHint=False, destructiveHint=False, openWorldHint=False))
def docgate_lint(
    file_path: FileArg,
    output_dir: OutArg = None,
    max_crops: Annotated[int, Field(description="Maximum number of defect crop PNGs to write (0-20). Default 8. "
                                                "Use 0 to get JSON only.", ge=0, le=20)] = 8,
    safe_margin_pt: Annotated[float | None, Field(description="Optional: warn (margin_overflow) when text is closer than "
                                                              "this many points to the left/right page edge (or half this distance to the top/bottom edge). Default off.",
                                                  ge=0, le=144)] = None,
    check_contrast: Annotated[bool, Field(description="Also warn about very low text/background contrast. Default true.")] = True,
) -> dict:
    """Visually QA a local PPTX, DOCX, PDF, HTML or XLSX file by rendering it with a real engine (LibreOffice / WeasyPrint) and checking layout. Detects text cut off at page edges (edge_clipping), overlapping text (text_overlap), blank pages/slides (blank_page), missing-font/tofu glyphs (missing_font), low contrast. For XLSX formula, ###, circular-reference or SUM checks use docgate_inspect_xlsx instead; use docgate_lint on XLSX only when the printed page layout matters. Returns gate_passed (true when there are no errors), issues with page + bbox coordinates in points and a fix_hint, and small defect crop PNG paths so you can inspect only the broken areas instead of full-page screenshots (typically 65-90% fewer vision tokens). Call after generating or editing a document and before delivering it; fix errors and re-run. Never modifies the input. Free and local."""
    return do_lint(file_path, output_dir, max_crops, safe_margin_pt, check_contrast)


@mcp.tool(annotations=ToolAnnotations(readOnlyHint=False, destructiveHint=False, openWorldHint=False))
def docgate_render_pdf(file_path: FileArg, output_dir: OutArg = None) -> dict:
    """Convert a local PPTX, DOCX, XLSX, HTML or PDF file to a PDF with a real rendering engine and return pdf_path plus page_count, page sizes, fonts used, fonts not embedded, and content margins per page. Use when the user asks to export/convert a document to PDF. It does NOT check for layout defects; call docgate_lint for QA. A .pdf input is copied and summarised (page count, fonts, margins) without linting. Never overwrites the input; writes into output_dir. Free and local."""
    return do_render_pdf(file_path, output_dir)


@mcp.tool(annotations=ToolAnnotations(readOnlyHint=True, openWorldHint=False))
def docgate_inspect_xlsx(file_path: Annotated[str, Field(description="Path to a local .xlsx workbook.")]) -> dict:
    """Audit a local Excel .xlsx workbook: recalculates formulas with LibreOffice and reports error cells (#REF!, #DIV/0!, #VALUE!, #NAME?, #NUM!, #NULL!) and warnings (#N/A), circular references, columns too narrow so numbers show as ### (xlsx_hash_overflow), clipped text, and SUM ranges that miss adjacent numbers, each with sheet name and cell address and a fix_hint. Returns gate_passed (true when there are no errors). Use for spreadsheet QA, 'check formulas', 'why does this cell show an error/###'. Free and local."""
    return do_inspect_xlsx(file_path)


@mcp.tool(annotations=ToolAnnotations(readOnlyHint=True, openWorldHint=False))
def docgate_check_credits() -> dict:
    """Report whether DocGate runs in free local mode or has a DOCGATE_API_KEY configured for the planned hosted cloud service, plus available rendering engines and limits. Never returns the key. Free."""
    return do_check_credits()


def main() -> None:
    if len(sys.argv) > 1 and sys.argv[1] in ("-h", "--help"):
        print("docgate-mcp: DocGate MCP server over stdio. Configure it in your MCP client; "
              "for terminal use run 'docgate --help'.")
        return
    if len(sys.argv) > 1 and sys.argv[1] in ("-V", "--version"):
        print(__version__)
        return
    mcp.run(transport="stdio")


if __name__ == "__main__":
    main()
