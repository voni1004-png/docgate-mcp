<!-- mcp-name: io.github.voni1004-png/docgate-mcp -->
# DocGate MCP

[![Indexed on TensorBlock MCP Index](https://mcp-index.tensorblock.co/v1/servers/github-voni1004-png-docgate-mcp-ed17d93b/badge.svg)](https://www.tensorblock.co/mcp/servers/github-voni1004-png-docgate-mcp-ed17d93b)

[![DocGate MCP on Glama](https://glama.ai/mcp/servers/voni1004-png/docgate-mcp/badges/score.svg)](https://glama.ai/mcp/servers/voni1004-png/docgate-mcp)


**Visual QA gate for AI-generated documents.** DocGate renders PPTX, DOCX, XLSX, PDF and HTML with real engines (LibreOffice, WeasyPrint), finds layout defects deterministically, and returns a pass/fail gate, defect coordinates and **small crops of only the broken areas**, so an agent does not need to look at full-page screenshots.

- Tools: `docgate_lint`, `docgate_render_pdf`, `docgate_inspect_xlsx`, `docgate_check_credits`
- Runs locally and offline. No API key needed. Input files are never modified.
- License: MIT

## For AI Agents (Instant Run via GitHub)

PyPI publication is pending, so run the server straight from GitHub (requires [`uv`](https://docs.astral.sh/uv/)):

```bash
# MCP server over stdio (works now, no PyPI needed)
uvx --from git+https://github.com/voni1004-png/docgate-mcp.git docgate-mcp

# CLI
uvx --from git+https://github.com/voni1004-png/docgate-mcp.git docgate --help
```

MCP client config (Cursor / Claude Desktop / Claude Code):

```json
{
  "mcpServers": {
    "docgate": {
      "command": "uvx",
      "args": ["--from", "git+https://github.com/voni1004-png/docgate-mcp.git", "docgate-mcp"]
    }
  }
}
```

After the PyPI release: `uvx docgate-mcp`. Machine-readable metadata: [`llms.txt`](llms.txt), [`server.json`](server.json) (registry name `io.github.voni1004-png/docgate-mcp`), [`smithery.yaml`](smithery.yaml), [`mcp.json`](mcp.json), Agent Skill [`skills/docgate/SKILL.md`](skills/docgate/SKILL.md).

## Why

AI agents that generate slides, reports and spreadsheets cannot reliably see layout problems: text spilling out of a box, overlapping text, content cut off at the edge, blank slides, missing-font boxes, or Excel cells showing `#REF!` or `###`. Sending every page image to a vision model is expensive and still misses spreadsheet formula errors. DocGate does the check deterministically and returns only the defect crops plus a fix hint for each issue.

## Install

Requirements: Python 3.10+, LibreOffice (`soffice`) for PPTX/DOCX/XLSX, and WeasyPrint (installed as a Python dependency) for HTML. Chrome/Chromium is optional and only used for an HTML layout probe (`--dump-dom`). Korean/CJK text needs Noto CJK or Nanum fonts.

```bash
pip install docgate-mcp        # after publication
# system engines
sudo apt install libreoffice fonts-noto-cjk fonts-nanum
```

MCP client config:

```json
{
  "mcpServers": {
    "docgate": {
      "command": "uvx",
      "args": ["docgate-mcp"],
      "env": { "DOCGATE_ALLOWED_DIRS": "/absolute/path/to/documents" }
    }
  }
}
```

## Tools

| Tool | Purpose |
|---|---|
| `docgate_lint` | Visual/layout lint for PPTX, DOCX, PDF, HTML, XLSX. Returns `gate_passed`, `issues[]` (code, severity, page, bbox in pt, fix_hint) and `defect_crops[]`. |
| `docgate_render_pdf` | Renders a document to PDF and returns page count, sizes, fonts, unembedded fonts and content margins. |
| `docgate_inspect_xlsx` | Excel audit: `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, circular references, `###` narrow columns, clipped text, SUM ranges missing adjacent numbers. Returns sheet + cell addresses. |
| `docgate_check_credits` | Reports free local mode vs `DOCGATE_API_KEY` status. Never returns the key. |

CLI (exit code 0 = gate passed, 1 = gate failed or error):

```bash
docgate lint deck.pptx
docgate render-pdf report.docx --output-dir ./out
docgate inspect-xlsx budget.xlsx
```

## Issue codes

| Code | Severity | Meaning |
|---|---|---|
| `edge_clipping` | error | Text at or beyond the page/slide edge, or an HTML element positioned outside the page |
| `text_overlap` | error | Two text runs overlap |
| `missing_font` | error | Replacement/tofu glyphs |
| `blank_page` | warning | Empty page or slide |
| `margin_overflow` | warning | Text closer than `safe_margin_pt` to the edge (optional) |
| `low_contrast` | warning | Very low text/background contrast |
| `off_page_object` | warning | Shape/image without text extends beyond the slide |
| `xlsx_*` | error/warning | Spreadsheet errors (see `docgate_inspect_xlsx`) |

`gate_passed` is true when there are no `error` issues. Warnings do not fail the gate.

## Measured results (v0.1.0 benchmark)

| File | gate_passed | errors | warnings | detected codes | full-page tokens | crop tokens | tokens saved | full PNG bytes | crop PNG bytes |
|---|---|---|---|---|---|---|---|---|---|
| good.pptx | true | 0 | 0 | none | 3315 | - | n/a (no crops) | 100288 | - |
| bad.pptx | false | 3 | 1 | edge_clipping x1, text_overlap x2, blank_page x1 | 3315 | 765 | 76.9% | 51690 | 19762 |
| good.docx | true | 0 | 0 | none | 1105 | - | n/a (no crops) | 25368 | - |
| bad.docx | false | 2 | 1 | edge_clipping x1, text_overlap x1, blank_page x1 | 3315 | 680 | 79.5% | 33880 | 10469 |
| good.html | true | 0 | 0 | none | 1105 | - | n/a (no crops) | 19783 | - |
| bad.html | false | 3 | 0 | text_overlap x1, edge_clipping x2 | 1105 | 765 | 30.8% | 17262 | 10511 |
| good_from_docx.pdf | true | 0 | 0 | none | 1105 | - | n/a (no crops) | 25368 | - |
| bad_from_docx.pdf | false | 2 | 1 | edge_clipping x1, text_overlap x1, blank_page x1 | 3315 | 680 | 79.5% | 33880 | 10469 |
| good.xlsx | true | 0 | 0 | none | 1105 | - | n/a (no crops) | 22556 | - |
| bad.xlsx | false | 10 | 1 | xlsx_err_div0 x1, xlsx_err_ref x1, xlsx_err_name x1, xlsx_err_value x2, xlsx_err_na x1, xlsx_circular_ref x2, xlsx_hash_overflow x2, xlsx_sum_mismatch x1 | 1105 | - | n/a (no crops) | 17301 | - |

Accuracy on this benchmark: 0 false positives on the 5 normal documents (gate passed, no warnings) and 0 missed defects on the 5 broken documents (every injected defect type was reported: edge clipping/overflow, text overlap, blank page/slide, #REF!, #DIV/0!, #VALUE!, #NAME?, #N/A, circular reference, ### narrow columns, SUM range gap).

Token savings depend on how many defects a page has: 76.9-79.5% on the broken multi-page PPTX/DOCX/PDF, but only 30.8% on the 1-page HTML with 3 separate defects. Documents that pass need no crops at all. The 85-90% target is therefore met only when defects are few relative to the page count.

Vision token estimate: `85 + 170 * ceil(w/512) * ceil(h/512)` per image.

## Security

- Optional path allow-list `DOCGATE_ALLOWED_DIRS`; symlinks, `..`, UNC paths and URLs are rejected.
- Limits: 50 MB per file (`DOCGATE_MAX_FILE_MB`), 100 pages (`DOCGATE_MAX_PAGES`), zip-bomb checks for OOXML, DOCTYPE/ENTITY rejection.
- HTML is sanitised before rendering: scripts, iframes, objects, external URLs and local files outside the HTML folder are removed; WeasyPrint uses a fetcher that only allows vetted local files and data images.
- LibreOffice runs headless with an isolated profile and macro execution disabled.
- Temporary directories are deleted after each call.

## Pricing (planned hosted service)

Local use is free and unlimited. Planned hosted cloud: Free 30 documents/month, Starter $19/month (400), Growth $79/month (2,000), pay-as-you-go $0.05/document.

---

# DocGate MCP (한국어)

**AI가 만든 문서의 시각 QA 게이트**입니다. PPTX, DOCX, XLSX, PDF, HTML을 실제 엔진(LibreOffice, WeasyPrint)으로 렌더링해 레이아웃 결함을 결정론적으로 찾고, 통과/실패 게이트와 결함 좌표, **문제가 있는 부분만 잘라낸 작은 크롭 PNG**를 돌려줍니다. 에이전트가 전체 페이지 스크린샷을 볼 필요가 없어 Vision 토큰을 크게 줄입니다.

- 툴: `docgate_lint`, `docgate_render_pdf`, `docgate_inspect_xlsx`, `docgate_check_credits`
- 로컬·오프라인 실행, API 키 불필요, 입력 파일은 수정하지 않습니다.
- 검출 항목: 페이지 경계 이탈/잘림(`edge_clipping`), 텍스트 겹침(`text_overlap`), 빈 페이지(`blank_page`), 폰트 깨짐(`missing_font`), 엑셀 수식 오류(`#REF!`, `#DIV/0!` 등), 순환 참조, `###` 열 너비 부족, 합계 범위 누락.
- 보안: 허용 폴더 목록(`DOCGATE_ALLOWED_DIRS`), 심볼릭 링크·`..`·UNC·URL 차단, 파일 50MB/100페이지 상한, 압축폭탄·XXE 차단, HTML 외부 네트워크 차단, LibreOffice 매크로 차단.
- 종료 코드: `docgate lint`는 게이트 통과 시 0, 실패 시 1을 반환해 CI에 바로 쓸 수 있습니다.
