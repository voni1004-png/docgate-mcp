"""End-to-end test over the real MCP stdio JSON-RPC protocol.

Run:  pytest -q tests/test_mcp_e2e.py
Env:  DOCGATE_TEST_SAMPLES  folder with fixtures (default: tests generate their own in a temp folder)
"""
from __future__ import annotations

import asyncio
import json
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import pytest
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client

ROOT = Path(__file__).resolve().parents[1]
EXPECTED_TOOLS = {"docgate_lint", "docgate_render_pdf", "docgate_inspect_xlsx", "docgate_check_credits"}


def _fixtures(tmp: Path) -> Path:
    env = os.environ.get("DOCGATE_TEST_SAMPLES")
    dst = tmp / "docs"
    dst.mkdir()
    gen = ROOT / "tests" / "make_fixtures.py"
    subprocess.run([sys.executable, str(gen), str(dst)], check=True)
    if env and Path(env).is_dir():
        pass
    return dst


def _payload(result) -> dict:
    if getattr(result, "structuredContent", None):
        sc = result.structuredContent
        return sc.get("result", sc) if isinstance(sc, dict) else sc
    return json.loads(result.content[0].text)


async def _session(tmp: Path, extra_env: dict | None = None):
    env = dict(os.environ)
    env.pop("DOCGATE_API_KEY", None)
    env.pop("DOCGATE_ALLOWED_DIRS", None)
    env["PYTHONPATH"] = str(ROOT / "src")
    if extra_env:
        env.update(extra_env)
    return StdioServerParameters(command=sys.executable, args=["-m", "docgate_mcp"], env=env, cwd=str(tmp))


async def _run() -> dict:
    tmp = Path(tempfile.mkdtemp(prefix="docgate_e2e_"))
    report: dict = {}
    try:
        docs = _fixtures(tmp)
        params = await _session(tmp)
        async with stdio_client(params) as (read, write):
            async with ClientSession(read, write) as s:
                init = await s.initialize()
                assert init.serverInfo.version == __import__("docgate_mcp").__version__, init.serverInfo
                report["server"] = f"{init.serverInfo.name} {init.serverInfo.version}"
                tools = (await s.list_tools()).tools
                names = {t.name for t in tools}
                assert names == EXPECTED_TOOLS, names
                report["tools"] = sorted(names)

                lint = {}
                for name, expect_pass in [("good.pptx", True), ("bad.pptx", False), ("good.docx", True),
                                          ("bad.docx", False), ("good.html", True), ("bad.html", False),
                                          ("good.xlsx", True), ("bad.xlsx", False)]:
                    r = _payload(await s.call_tool("docgate_lint", {"file_path": str(docs / name),
                                                                   "output_dir": str(tmp / "out")}))
                    assert r["ok"], r
                    assert r["gate_passed"] is expect_pass, (name, r["summary"], r["issues"])
                    if not expect_pass and name != "bad.xlsx":
                        assert r["defect_crops"], (name, "no crops")
                        for c in r["defect_crops"]:
                            assert Path(c["path"]).is_file()
                    lint[name] = {"gate_passed": r["gate_passed"], "by_code": r["summary"]["by_code"],
                                  "crops": len(r["defect_crops"])}
                codes = lint["bad.pptx"]["by_code"]
                assert codes.get("edge_clipping") and codes.get("text_overlap") and codes.get("blank_page"), codes
                codes = lint["bad.html"]["by_code"]
                assert codes.get("edge_clipping", 0) >= 2 and codes.get("text_overlap"), codes
                report["lint"] = lint

                x = _payload(await s.call_tool("docgate_inspect_xlsx", {"file_path": str(docs / "bad.xlsx")}))
                assert x["ok"] and x["gate_passed"] is False, x
                got = {(i["cell"], i["code"]) for i in x["issues"]}
                for need in [("C2", "xlsx_err_div0"), ("F2", "xlsx_err_ref"), ("C4", "xlsx_err_value"),
                             ("G2", "xlsx_hash_overflow")]:
                    assert need in got, (need, got)
                g = _payload(await s.call_tool("docgate_inspect_xlsx", {"file_path": str(docs / "good.xlsx")}))
                assert g["ok"] and g["gate_passed"] is True and not [i for i in g["issues"] if i["severity"] == "error"], g
                bad_fmt = _payload(await s.call_tool("docgate_inspect_xlsx", {"file_path": str(docs / "good.docx")}))
                assert bad_fmt["ok"] is False and bad_fmt["error"] == "unsupported_format", bad_fmt
                report["inspect_xlsx"] = {"bad_codes": x["summary"]["by_code"], "good_gate": g["gate_passed"]}

                for name in ["good.pptx", "good.docx", "good.xlsx", "good.html"]:
                    rp = _payload(await s.call_tool("docgate_render_pdf", {"file_path": str(docs / name),
                                                                          "output_dir": str(tmp / "pdf")}))
                    assert rp["ok"] and Path(rp["pdf_path"]).is_file() and rp["page_count"] >= 1, rp
                    report.setdefault("render_pdf", {})[name] = rp["page_count"]

                c = _payload(await s.call_tool("docgate_check_credits", {}))
                assert c["ok"] and c["mode"] == "local_free" and c["api_key_configured"] is False, c
                report["credits"] = c["mode"]

                # security
                outside = tmp / "outside"
                outside.mkdir()
                shutil.copy(docs / "good.docx", outside / "good.docx")
                link = docs / "link.docx"
                link.symlink_to(outside / "good.docx")
                sec = {}
                cases = {
                    "dotdot": str(docs / ".." / "outside" / "good.docx"),
                    "symlink": str(link),
                    "url": "https://example.com/a.docx",
                    "file_url": "file:///etc/passwd",
                    "unc": "\\\\server\\share\\a.docx",
                    "missing": str(docs / "nope.docx"),
                    "unsupported": str(docs / "x.txt"),
                }
                (docs / "x.txt").write_text("hi")
                for k, p in cases.items():
                    r = _payload(await s.call_tool("docgate_lint", {"file_path": p}))
                    assert r["ok"] is False, (k, r)
                    sec[k] = r["error"]
                assert sec["symlink"] == "symlink_not_allowed", sec
                assert sec["url"] == "invalid_path" and sec["file_url"] == "invalid_path" and sec["unc"] == "invalid_path", sec
                assert sec["missing"] == "file_not_found", sec
                report["security_unrestricted"] = sec
        return report
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


async def _allowlist() -> dict:
    tmp = Path(tempfile.mkdtemp(prefix="docgate_allow_"))
    try:
        docs = _fixtures(tmp)
        allowed = tmp / "allowed"
        allowed.mkdir()
        shutil.copy(docs / "good.docx", allowed / "good.docx")
        outside = tmp / "outside"
        outside.mkdir()
        shutil.copy(docs / "good.docx", outside / "good.docx")
        (allowed / "escape.docx").symlink_to(outside / "good.docx")
        params = await _session(tmp, {"DOCGATE_ALLOWED_DIRS": str(allowed)})
        res = {}
        async with stdio_client(params) as (read, write):
            async with ClientSession(read, write) as s:
                await s.initialize()
                ok = _payload(await s.call_tool("docgate_lint", {"file_path": str(allowed / "good.docx")}))
                assert ok["ok"] and ok["gate_passed"], ok
                for k, p in {"outside": str(outside / "good.docx"), "outside_missing": str(outside / "nope.docx"),
                             "dotdot": str(allowed / ".." / "outside" / "good.docx"),
                             "symlink_escape": str(allowed / "escape.docx")}.items():
                    r = _payload(await s.call_tool("docgate_lint", {"file_path": p}))
                    assert r["ok"] is False, (k, r)
                    res[k] = r["error"]
                assert res["outside"] == "path_not_allowed" and res["dotdot"] == "invalid_path", res
                assert res["outside_missing"] == "path_not_allowed", res
                r = _payload(await s.call_tool("docgate_render_pdf", {"file_path": str(allowed / "good.docx"),
                                                                     "output_dir": str(outside / "o")}))
                assert r["ok"] is False and r["error"] == "path_not_allowed", r
                res["output_outside"] = r["error"]
        return res
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def test_mcp_stdio_e2e():
    report = asyncio.run(_run())
    print(json.dumps(report, ensure_ascii=False, indent=2))


def test_mcp_allowlist_and_symlink_escape():
    res = asyncio.run(_allowlist())
    print(json.dumps(res, ensure_ascii=False))
