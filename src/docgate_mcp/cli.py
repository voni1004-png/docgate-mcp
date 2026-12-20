"""docgate command line interface.

  docgate lint <file> [--output-dir DIR] [--max-crops N] [--safe-margin-pt PT] [--no-contrast]
  docgate render-pdf <file> [--output-dir DIR]
  docgate inspect-xlsx <file>
  docgate credits
  docgate serve            (run the MCP server over stdio)

Exit codes: 0 success and gate passed, 1 gate failed or structured error, 2 usage error.
"""
from __future__ import annotations

import argparse
import json
import sys

from . import __version__, server


def _emit(obj: dict, gate: bool = True) -> int:
    print(json.dumps(obj, ensure_ascii=False, indent=2))
    if not obj.get("ok"):
        return 1
    if gate and obj.get("gate_passed") is False:
        return 1
    return 0


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="docgate",
                                description="DocGate: visual QA lint for PPTX/DOCX/PDF/HTML/XLSX, PDF rendering, Excel audit.")
    p.add_argument("--version", action="version", version=f"docgate {__version__}")
    sub = p.add_subparsers(dest="cmd", required=True)
    l = sub.add_parser("lint", help="visual/layout lint; exit 1 if gate_passed is false")
    l.add_argument("file")
    l.add_argument("--output-dir", default=None)
    l.add_argument("--max-crops", type=int, default=8)
    l.add_argument("--safe-margin-pt", type=float, default=None)
    l.add_argument("--no-contrast", action="store_true")
    r = sub.add_parser("render-pdf", help="render to PDF and summarise pages/fonts/margins")
    r.add_argument("file")
    r.add_argument("--output-dir", default=None)
    x = sub.add_parser("inspect-xlsx", help="audit Excel formulas; exit 1 if gate_passed is false")
    x.add_argument("file")
    sub.add_parser("credits", help="show local/cloud mode")
    sub.add_parser("serve", help="run the MCP server over stdio")
    return p


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    if args.cmd == "lint":
        return _emit(server.do_lint(args.file, args.output_dir, args.max_crops, args.safe_margin_pt, not args.no_contrast))
    if args.cmd == "render-pdf":
        return _emit(server.do_render_pdf(args.file, args.output_dir), gate=False)
    if args.cmd == "inspect-xlsx":
        return _emit(server.do_inspect_xlsx(args.file))
    if args.cmd == "credits":
        return _emit(server.do_check_credits(), gate=False)
    if args.cmd == "serve":
        server.main()
        return 0
    return 2


if __name__ == "__main__":
    sys.exit(main())
