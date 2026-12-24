<!-- mcp-name: io.github.voni1004-png/docgate-mcp -->
# DocGate MCP

[![DocGate MCP on Glama](https://glama.ai/mcp/servers/voni1004-png/docgate-mcp/badges/score.svg)](https://glama.ai/mcp/servers/voni1004-png/docgate-mcp)

**Visual QA gate for AI-generated documents.** DocGate renders PPTX, DOCX, XLSX, PDF and HTML with real engines (LibreOffice, WeasyPrint), finds layout defects deterministically, and returns a pass/fail gate, defect coordinates and **small crops of only the broken areas**, so an agent does not need to look at full-page screenshots.

**Who it is for:** AI agents and developers that generate slides, reports or spreadsheets (for example with python-pptx, python-docx, openpyxl or an Office MCP) and want an automatic check before the file is delivered, plus CI pipelines that should fail on broken documents.

- Tools: `docgate_lint`, `docgate_render_pdf`, `docgate_inspect_xlsx`, `docgate_check_credits`
- Runs locally and offline. No API key needed. Input files are never modified.
- License: MIT

## Quick start (one line)

```bash
uvx --from git+https://github.com/voni1004-png/docgate-mcp.git docgate lint deck.pptx
```

This runs the CLI straight from GitHub (requires [`uv`](https://docs.astral.sh/uv/) and Git). PPTX/DOCX/XLSX also need LibreOffice installed (see [Install](#install)). After the PyPI release the same command becomes `uvx --from docgate-mcp docgate lint deck.pptx` (the package is `docgate-mcp`, the CLI command is `docgate`).

## Before / After (synthetic demo)

![Before/after: a synthetic deck with overlapping text, text cut off at the slide edge and a blank slide fails the gate and returns three defect crops; after fixing each issue with its fix_hint the same check passes](docs/demo/before_after.png)

Synthetic 4-slide deck: before the fix `docgate lint` reports `gate_passed: false` with 3 errors (text_overlap x2, edge_clipping x1) and 1 warning (blank_page x1), and returns 3 small defect crops instead of 4 full-slide images. After applying each `fix_hint` (enlarge the overflowing box, separate the overlapping boxes, move the text box back onto the slide, fill or delete the blank slide) the re-check reports `gate_passed: true`. Demo files: [`docs/demo/`](docs/demo/) (both PPTX files, crops, lint JSON, `demo_summary.json`; regenerate with `python docs/demo/make_demo.py`).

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

After the PyPI release: `uvx docgate-mcp`. Machine-readable metadata: [`llms.txt`](llms.txt), [`server.json`](server.json) (MCP Registry manifest for the PyPI release; registry name `io.github.voni1004-png/docgate-mcp`), [`smithery.yaml`](smithery.yaml), [`mcp.json`](mcp.json), Agent Skill [`skills/docgate/SKILL.md`](skills/docgate/SKILL.md).

## Why

AI agents that generate slides, reports and spreadsheets cannot reliably see layout problems: text spilling out of a box, overlapping text, content cut off at the edge, blank slides, missing-font boxes, or Excel cells showing `#REF!` or `###`. Sending every page image to a vision model is expensive and still misses spreadsheet formula errors. DocGate does the check deterministically and returns only the defect crops plus a fix hint for each issue.

## Install

Requirements: Python 3.10+, [`uv`](https://docs.astral.sh/uv/) (for the one-line commands), LibreOffice (`soffice`) for PPTX/DOCX/XLSX, and WeasyPrint (installed as a Python dependency) for HTML. WeasyPrint needs the system Pango libraries (normally present on desktop Linux; on macOS `brew install pango`); if it cannot load, DocGate falls back to LibreOffice for HTML. Chrome/Chromium is optional and only used for an HTML layout probe. Korean/CJK text needs Noto CJK or Nanum fonts.

```bash
# now (PyPI publication pending): run from GitHub
uvx --from git+https://github.com/voni1004-png/docgate-mcp.git docgate --help

# after the PyPI release
pip install docgate-mcp        # or: uvx docgate-mcp

# system engines
sudo apt install libreoffice fonts-noto-cjk fonts-nanum
```

MCP client config:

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

After the PyPI release you can shorten `args` to `["docgate-mcp"]`. Optional: add `"env": { "DOCGATE_ALLOWED_DIRS": "/absolute/path/to/documents" }` to restrict which folders DocGate may read and write. Replace the placeholder with real folders separated by the OS path separator; if the variable is set, every path outside those folders is rejected.

## Tools

| Tool | Purpose |
|---|---|
| `docgate_lint` | Visual/layout lint for PPTX, DOCX, PDF, HTML, XLSX. Returns `gate_passed`, `issues[]` (code, severity, page, bbox in pt, fix_hint) and `defect_crops[]`. |
| `docgate_render_pdf` | Renders a document to PDF and returns page count, sizes, fonts, unembedded fonts and content margins. |
| `docgate_inspect_xlsx` | Excel audit: `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, circular references, `###` narrow columns, clipped text, SUM ranges missing adjacent numbers. Returns sheet + cell addresses. |
| `docgate_check_credits` | Reports free local mode vs `DOCGATE_API_KEY` status. Never returns the key. |

CLI (exit code 0 = gate passed, 1 = gate failed or error, 2 = usage error):

```bash
docgate lint deck.pptx
docgate render-pdf report.docx --output-dir ./out
docgate inspect-xlsx budget.xlsx
```

## Usage examples

Check a generated deck and read the gate result (uses the synthetic demo deck; clone this repository first, or replace the path with your own .pptx):

```bash
uvx --from git+https://github.com/voni1004-png/docgate-mcp.git docgate lint docs/demo/quarterly_review_synthetic.pptx --output-dir ./docgate_output
echo "exit code: $?"     # 1 = gate failed
```

Shortened output:

```json
{
  "gate_passed": false,
  "summary": {"pages": 4, "errors": 3, "warnings": 1,
              "by_code": {"text_overlap": 2, "blank_page": 1, "edge_clipping": 1}},
  "issues": [
    {"id": "D001", "code": "text_overlap", "severity": "error", "page": 2,
     "fix_hint": "Separate the overlapping text: move one box, reduce font size, or shorten the text so lines no longer collide."}
  ],
  "defect_crops": [{"path": ".../docgate_output/..._p002_01_text_overlap.png", "page": 2}]
}
```

Other common uses:

```bash
# JSON only, no crop PNGs
docgate lint report.docx --max-crops 0

# also warn when text is closer than 18 pt to the left/right edge
docgate lint report.pdf --safe-margin-pt 18

# audit formulas in a workbook (#REF!, #DIV/0!, ###, circular references, SUM gaps)
docgate inspect-xlsx budget.xlsx

# export to PDF and list fonts / margins
docgate render-pdf slides.pptx --output-dir ./out

# CI gate: fail the job when any document fails
for f in output/*.pptx; do docgate lint "$f" --max-crops 0 > /dev/null || exit 1; done
```

From an MCP client, ask the agent: "Check `deck.pptx` with docgate_lint, fix every error using its fix_hint, and run it again until gate_passed is true."

## Issue codes

| Code | Severity | Meaning |
|---|---|---|
| `edge_clipping` | error | Text at or beyond the page/slide edge, or an HTML element positioned outside the page |
| `text_overlap` | error | Two text runs overlap |
| `missing_font` | error | Replacement/tofu glyphs |
| `blank_page` | warning | Empty page or slide |
| `margin_overflow` | warning | Text closer than `safe_margin_pt` to the edge (optional) |
| `low_contrast` | warning | Very low text/background contrast (below 1.8:1, including text the same colour as its background) |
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

Re-checked with v0.1.1 (including the low_contrast fix): all 10 files give the same gate result and issue codes as in this table.

Accuracy on this benchmark: 0 false positives on the 5 normal documents (gate passed, no warnings) and 0 missed defects on the 5 broken documents (every injected defect type was reported: edge clipping/overflow, text overlap, blank page/slide, #REF!, #DIV/0!, #VALUE!, #NAME?, #N/A, circular reference, ### narrow columns, SUM range gap).

Token savings depend on how many defects a page has: 76.9-79.5% on the broken multi-page PPTX/DOCX/PDF, but only 30.8% on the 1-page HTML with 3 separate defects. Documents that pass need no crops at all. Token savings are largest when defects are few relative to the page count.

Vision token estimate: `85 + 170 * ceil(w/512) * ceil(h/512)` per image.

## Security

- Optional path allow-list `DOCGATE_ALLOWED_DIRS`; symlinks, `..`, UNC paths and URLs are rejected.
- Limits: 50 MB per file (`DOCGATE_MAX_FILE_MB`), 100 pages (`DOCGATE_MAX_PAGES`), zip-bomb checks for OOXML, DOCTYPE/ENTITY rejection.
- HTML is sanitised before rendering: scripts, iframes, objects, external URLs and local files outside the HTML folder are removed; WeasyPrint uses a fetcher that only allows vetted local files and data images.
- LibreOffice runs headless with an isolated profile and macro execution disabled.
- Temporary directories are deleted after each call.

## Limitations

- DocGate reports defects; it does not edit documents. Apply each `fix_hint` yourself or let the agent do it.
- Results depend on rendering: LibreOffice may lay out a file slightly differently from Microsoft Office, and missing fonts are substituted.
- Legacy `.ppt`, `.doc`, `.xls`, macro files (`.pptm` etc.) and password-protected files are not supported.
- `low_contrast` only warns below 1.8:1 (very low contrast); moderately faint text is not flagged. Text hidden behind an opaque shape, or faint semi-transparent watermark text, can also be reported as low contrast.

## Pricing (planned hosted service)

Local use is free and unlimited. Planned hosted cloud: Free 30 documents/month, Starter $19/month (400), Growth $79/month (2,000), pay-as-you-go $0.05/document.

---

# DocGate MCP (한국어)

**AI가 만든 문서의 시각 QA 게이트**입니다. PPTX, DOCX, XLSX, PDF, HTML을 실제 엔진(LibreOffice, WeasyPrint)으로 렌더링해 레이아웃 결함을 결정론적으로 찾고, 통과/실패 게이트와 결함 좌표, **문제가 있는 부분만 잘라낸 작은 크롭 PNG**를 돌려줍니다. 에이전트가 전체 페이지 스크린샷을 볼 필요가 없어 Vision 토큰을 크게 줄입니다.

**이런 분께 맞습니다:** python-pptx·python-docx·openpyxl이나 Office MCP 등으로 슬라이드·보고서·엑셀을 자동 생성하는 AI 에이전트와 개발자, 그리고 깨진 문서가 있으면 실패해야 하는 CI 파이프라인.

![합성 데모 Before/After](docs/demo/before_after.png)

합성 4장짜리 슬라이드입니다. 고치기 전에는 오류 3개(텍스트 겹침 2, 가장자리 잘림 1)와 경고 1개(빈 슬라이드)로 게이트가 실패하고, 결함 부분만 잘라낸 크롭 3장을 돌려줍니다. 각 `fix_hint`대로 고친 뒤 다시 검사하면 통과합니다.

## 한 줄 실행

```bash
uvx --from git+https://github.com/voni1004-png/docgate-mcp.git docgate lint 발표자료.pptx
```

[`uv`](https://docs.astral.sh/uv/)와 Git이 필요합니다. PPTX/DOCX/XLSX는 LibreOffice가 설치되어 있어야 합니다. PyPI 등록 후에는 `uvx --from docgate-mcp docgate lint 발표자료.pptx`로 바꿀 수 있습니다(패키지 이름은 `docgate-mcp`, 명령어 이름은 `docgate`).

MCP 클라이언트(Cursor / Claude Desktop / Claude Code) 설정:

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

## 사용 예

```bash
docgate lint 보고서.docx --max-crops 0          # 크롭 없이 JSON만
docgate lint 보고서.pdf --safe-margin-pt 18     # 가장자리 18pt 안쪽 여백 경고 추가
docgate inspect-xlsx 예산.xlsx                  # 수식 오류, ###, 순환 참조, 합계 범위 누락
docgate render-pdf 발표자료.pptx --output-dir ./out
```

종료 코드는 게이트 통과 시 0, 실패 또는 오류 시 1, 사용법 오류 시 2입니다.

- 툴: `docgate_lint`, `docgate_render_pdf`, `docgate_inspect_xlsx`, `docgate_check_credits`
- 로컬·오프라인 실행, API 키 불필요, 입력 파일은 수정하지 않습니다.
- 검출 항목: 페이지 경계 이탈/잘림(`edge_clipping`), 텍스트 겹침(`text_overlap`), 빈 페이지(`blank_page`), 폰트 깨짐(`missing_font`), 매우 낮은 대비(`low_contrast`, v0.1.1부터 희미하거나 배경과 같은 색인 글자도 경고), 엑셀 수식 오류(`#REF!`, `#DIV/0!` 등), 순환 참조, `###` 열 너비 부족, 합계 범위 누락.
- 보안: 허용 폴더 목록(`DOCGATE_ALLOWED_DIRS`), 심볼릭 링크·`..`·UNC·URL 차단, 파일 50MB/100페이지 상한, 압축폭탄·XXE 차단, HTML 외부 네트워크 차단, LibreOffice 매크로 차단.
- 한계: `low_contrast`는 대비 1.8:1 미만일 때만 경고하며, 위에 덮인 도형에 가려진 글자나 반투명 워터마크 글자도 낮은 대비로 보고될 수 있습니다. 결함을 알려 줄 뿐 문서를 직접 고치지는 않습니다. LibreOffice 렌더링 결과가 Microsoft Office와 조금 다를 수 있습니다. 구형 `.ppt/.doc/.xls`, 매크로 파일, 암호가 걸린 파일은 지원하지 않습니다.
