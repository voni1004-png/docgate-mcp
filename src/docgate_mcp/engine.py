"""DocGate deterministic document lint engine.

Pipeline: input guard -> real-engine PDF rendering (LibreOffice headless for PPTX/DOCX/XLSX,
WeasyPrint for HTML (fallbacks: LibreOffice, Chrome), native for PDF) -> PyMuPDF text-line bbox analysis +
pixel checks -> defect crops (small PNGs around defects only) -> JSON gate.

The engine never modifies the input file.
"""
from __future__ import annotations

import hashlib
import html as html_mod
import ipaddress
import math
import os
import re
import secrets
import base64
import shutil
import signal
import stat
import subprocess
import sys
import tempfile
import time
import zipfile
from html.parser import HTMLParser
from pathlib import Path
from typing import Any
from urllib.parse import unquote, urlsplit
from xml.etree import ElementTree as ET

import pymupdf

__all__ = ["DocGateError", "lint", "render_pdf", "inspect_xlsx", "resolve_input", "resolve_output_dir",
           "SUPPORTED_EXTS", "engine_status"]

SUPPORTED_EXTS = {".pptx", ".docx", ".xlsx", ".pdf", ".html", ".htm"}
OOXML_EXTS = {".pptx", ".docx", ".xlsx"}
MAX_FILE_BYTES = int(os.environ.get("DOCGATE_MAX_FILE_MB", "50")) * 1024 * 1024
MAX_PAGES = int(os.environ.get("DOCGATE_MAX_PAGES", "100"))
MAX_ZIP_ENTRIES = 5000
MAX_ZIP_UNCOMPRESSED = 300 * 1024 * 1024
MAX_ZIP_RATIO = 200
MAX_PATH_LEN = 4096
RENDER_TIMEOUT = int(os.environ.get("DOCGATE_RENDER_TIMEOUT", "120"))
MAX_CELLS = 200_000

RENDER_DPI = 110
FAINT_INK_DIFF = 12  # gray levels; used only when a text region has no strong ink
CROP_PAD_PT = 14
CROP_MAX_SIDE = 1024
CROP_MIN_SIDE = 96

ERROR_CODES = {
    "edge_clipping": "error",
    "text_overlap": "error",
    "blank_page": "warning",
    "missing_font": "error",
    "margin_overflow": "warning",
    "low_contrast": "warning",
    "off_page_object": "warning",
}
FIX_HINTS = {
    "edge_clipping": "Move or resize the element so all of its text sits inside the page; if text was cut off, shorten it or enlarge its box.",
    "text_overlap": "Separate the overlapping text: move one box, reduce font size, or shorten the text so lines no longer collide.",
    "blank_page": "Remove the empty page/slide or the extra page break, unless it is intentional (then ignore this warning).",
    "missing_font": "Replace the missing font with an installed font that covers these characters (e.g. Noto Sans / Noto Sans KR / NanumGothic) and embed fonts on export.",
    "margin_overflow": "Move content back inside the safe margins (at least ~0.25 in from the page edge).",
    "low_contrast": "Increase contrast between text and its background (aim for >= 3:1).",
    "off_page_object": "Move the shape/image fully onto the slide or accept the bleed intentionally.",
}


class DocGateError(Exception):
    """Input/processing problem with a stable code and an actionable hint."""

    def __init__(self, code: str, message: str, hint: str | None = None):
        super().__init__(message)
        self.code, self.message, self.hint = code, message, hint


# --------------------------------------------------------------------------- path guard
def allowed_roots() -> list[Path] | None:
    """None = unrestricted. If DOCGATE_ALLOWED_DIRS is set but empty/invalid, deny everything (fail closed)."""
    if "DOCGATE_ALLOWED_DIRS" not in os.environ:
        return None
    raw = os.environ.get("DOCGATE_ALLOWED_DIRS", "")
    return [Path(p.strip()).expanduser().resolve() for p in raw.split(os.pathsep) if p.strip()]


def _is_unc(raw: str) -> bool:
    return raw.strip().startswith(("\\\\", "//"))


def _within(p: Path, roots: list[Path] | None) -> bool:
    if roots is None:
        return True
    return any(p == r or r in p.parents for r in roots)


_SCHEME = re.compile(r"^[A-Za-z][A-Za-z0-9+.\-]*:")


def _precheck_path(raw: str, what: str) -> Path:
    if not isinstance(raw, str) or not raw.strip():
        raise DocGateError("invalid_path", f"{what} is empty.", "Pass the absolute path of a local file.")
    if len(raw) > MAX_PATH_LEN or "\x00" in raw:
        raise DocGateError("invalid_path", f"{what} is invalid (too long or contains NUL).")
    s = raw.strip()
    if _is_unc(s):
        raise DocGateError("invalid_path", f"Network (UNC) paths are not supported for {what}.",
                           "Copy the file to a local folder and pass that local path.")
    if _SCHEME.match(s) and not re.match(r"^[A-Za-z]:[\\/]", s):
        raise DocGateError("invalid_path", f"Only local file paths are supported for {what}, not URLs or URI schemes.",
                           "Download the file first, then pass its local path.")
    if ".." in Path(s).parts:
        raise DocGateError("invalid_path", f"{what} contains '..' path traversal, which is not allowed.",
                           "Pass the normalized absolute path without '..'.")
    p = Path(s).expanduser()
    if not p.is_absolute():
        p = Path.cwd() / p
    return p


def _check_components_no_symlink(p: Path) -> None:
    """Reject if the final path or any parent below the root is a symlink (defence in depth)."""
    cur = p
    parts = [cur] + list(cur.parents)
    for c in parts:
        try:
            if c.is_symlink():
                raise DocGateError("symlink_not_allowed", "Symbolic links are not allowed for DocGate inputs/outputs.",
                                   "Pass the real file path (resolve the link yourself) inside an allowed folder.")
        except OSError:
            pass


def resolve_input(file_path: str) -> Path:
    p = _precheck_path(file_path, "file_path")
    roots = allowed_roots()
    norm = Path(os.path.normpath(str(p)))
    if not _within(norm, roots):
        raise DocGateError("path_not_allowed", "This file is outside the folders allowed by DOCGATE_ALLOWED_DIRS.",
                           "Move the file into an allowed folder or ask the user to extend DOCGATE_ALLOWED_DIRS.")
    if ".." in p.parts:
        # normalize and re-check; still reject symlink hops below
        pass
    _check_components_no_symlink(norm)
    try:
        rp = p.resolve(strict=True)
    except (FileNotFoundError, RuntimeError, OSError):
        raise DocGateError("file_not_found", "File not found.", "Check the path and use an absolute path.")
    if not _within(rp, roots):
        raise DocGateError("path_not_allowed", "This file is outside the folders allowed by DOCGATE_ALLOWED_DIRS.",
                           "Move the file into an allowed folder or ask the user to extend DOCGATE_ALLOWED_DIRS.")
    try:
        st = rp.stat()
    except OSError:
        raise DocGateError("file_not_found", "File not found.")
    if not stat.S_ISREG(st.st_mode):
        raise DocGateError("not_a_file", "Path is not a regular file.", "Pass the path of one document file.")
    ext = rp.suffix.lower()
    if ext not in SUPPORTED_EXTS:
        raise DocGateError("unsupported_format", f"Unsupported file extension '{ext or '(none)'}'.",
                           "Supported: .pptx, .docx, .xlsx, .pdf, .html, .htm")
    if st.st_size > MAX_FILE_BYTES:
        raise DocGateError("file_too_large", f"File is larger than the {MAX_FILE_BYTES // (1024 * 1024)} MB limit.",
                           "Split the document or raise DOCGATE_MAX_FILE_MB.")
    if st.st_size == 0:
        raise DocGateError("empty_file", "File is empty.")
    return rp


def resolve_output_dir(src: Path, output_dir: str | None) -> Path:
    if output_dir is not None and not isinstance(output_dir, str):
        raise DocGateError("invalid_output_dir", "output_dir must be a string.")
    if output_dir:
        d = _precheck_path(output_dir, "output_dir")
    elif os.environ.get("DOCGATE_OUTPUT_DIR"):
        d = _precheck_path(os.environ["DOCGATE_OUTPUT_DIR"], "DOCGATE_OUTPUT_DIR")
    else:
        d = src.parent / "docgate_output"
    roots = allowed_roots()
    norm = Path(os.path.normpath(str(d)))
    if not _within(norm, roots):
        raise DocGateError("path_not_allowed", "output_dir is outside the folders allowed by DOCGATE_ALLOWED_DIRS.",
                           "Omit output_dir to use <source folder>/docgate_output.")
    # a symlinked output dir could redirect writes
    probe = norm
    while not probe.exists() and probe != probe.parent:
        probe = probe.parent
    _check_components_no_symlink(probe)
    try:
        rd = norm.resolve()
    except (OSError, RuntimeError):
        raise DocGateError("invalid_output_dir", "output_dir could not be resolved.")
    if not _within(rd, roots):
        raise DocGateError("path_not_allowed", "output_dir is outside the folders allowed by DOCGATE_ALLOWED_DIRS.")
    if rd.exists() and not rd.is_dir():
        raise DocGateError("invalid_output_dir", "output_dir exists and is not a directory.")
    try:
        rd.mkdir(parents=True, exist_ok=True)
    except OSError as e:
        raise DocGateError("invalid_output_dir", f"Cannot create output_dir ({e.strerror}).")
    return rd


# --------------------------------------------------------------------------- file type / zip guard
def _sniff(path: Path) -> str:
    with open(path, "rb") as f:
        head = f.read(8)
    ext = path.suffix.lower()
    if ext in OOXML_EXTS:
        if not head.startswith(b"PK\x03\x04"):
            raise DocGateError("invalid_file", f"File is not a valid {ext} (OOXML zip) file.",
                               "Legacy .ppt/.doc/.xls binary formats are not supported; re-save as OOXML.")
        return ext
    if ext == ".pdf":
        if not head.startswith(b"%PDF"):
            raise DocGateError("invalid_file", "File is not a valid PDF.")
        return ext
    return ".html"


_DOCTYPE = re.compile(rb"<!\s*(DOCTYPE|ENTITY)", re.I)


def check_zip_safety(path: Path) -> dict:
    try:
        zf = zipfile.ZipFile(path)
    except zipfile.BadZipFile:
        raise DocGateError("invalid_file", "File is not a readable OOXML zip archive.")
    with zf:
        infos = zf.infolist()
        if len(infos) > MAX_ZIP_ENTRIES:
            raise DocGateError("zip_bomb_suspected", f"Archive has too many entries ({len(infos)} > {MAX_ZIP_ENTRIES}).")
        total = 0
        for zi in infos:
            name = zi.filename
            if name.startswith(("/", "\\")) or ".." in Path(name.replace("\\", "/")).parts or ":" in name.split("/")[0]:
                raise DocGateError("unsafe_archive", "Archive contains an unsafe entry path.")
            if zi.flag_bits & 0x1:
                raise DocGateError("encrypted_file", "Encrypted/password-protected Office files are not supported.",
                                   "Remove the password protection and retry.")
            total += zi.file_size
            if total > MAX_ZIP_UNCOMPRESSED:
                raise DocGateError("zip_bomb_suspected", "Archive uncompressed size exceeds the safety limit.")
            if zi.compress_size > 0 and zi.file_size > 1024 * 1024 and zi.file_size / zi.compress_size > MAX_ZIP_RATIO:
                raise DocGateError("zip_bomb_suspected", "Archive entry has a suspicious compression ratio.")
        names = set(zf.namelist())
        macro_parts = [n for n in names if n.lower().endswith("vbaproject.bin") or "/macros/" in n.lower()
                       or n.lower().endswith("vbadata.xml")]
        if macro_parts:
            raise DocGateError("macros_not_allowed", "Document contains macros (VBA), which DocGate rejects.",
                               "Save the document without macros (.pptx/.docx/.xlsx) and retry.")
        for n in names:
            if n.lower().endswith(".rels"):
                data = zf.read(n)
                for m in re.finditer(rb"<Relationship\b[^>]*>", data):
                    tag = m.group(0)
                    if b'TargetMode="External"' not in tag and b"TargetMode='External'" not in tag:
                        continue
                    if b"/hyperlink" in tag:
                        continue  # plain hyperlinks are not fetched when rendering
                    tm = re.search(rb"""Target\s*=\s*["']([^"']*)["']""", tag)
                    tgt = (tm.group(1) if tm else b"").decode("utf-8", "replace").strip().lower()
                    if tgt.startswith(("http://", "https://", "ftp://", "file://", "\\\\", "//", "smb:")) or "://" in tgt:
                        raise DocGateError("external_link_blocked",
                                           "Document links to an external resource (external relationship), which DocGate rejects for safety.",
                                           "Remove linked (non-embedded) images/objects or external links, embed them, and retry.")
        if "[Content_Types].xml" not in names:
            raise DocGateError("invalid_file", "Archive is not an Office Open XML document.")
        # stream-verify actual sizes and reject DTD/entity declarations (XXE)
        real_total = 0
        for zi in infos:
            if zi.is_dir():
                continue
            n = zi.filename.lower()
            xml_like = n.endswith((".xml", ".rels", ".vml"))
            with zf.open(zi) as fh:
                first = True
                while True:
                    chunk = fh.read(1 << 20)
                    if not chunk:
                        break
                    real_total += len(chunk)
                    if real_total > MAX_ZIP_UNCOMPRESSED:
                        raise DocGateError("zip_bomb_suspected", "Archive expands beyond the safety limit.")
                    if xml_like and _DOCTYPE.search(chunk):
                        raise DocGateError("unsafe_xml", "Document XML contains a DOCTYPE/ENTITY declaration (rejected).")
                    first = False
        return {"entries": len(infos), "uncompressed_bytes": real_total}


# --------------------------------------------------------------------------- external tools
def find_soffice() -> str | None:
    for c in (os.environ.get("DOCGATE_SOFFICE"), "soffice", "libreoffice"):
        if c and (shutil.which(c) or Path(c).is_file()):
            return shutil.which(c) or c
    if sys.platform == "darwin" and Path("/Applications/LibreOffice.app/Contents/MacOS/soffice").is_file():
        return "/Applications/LibreOffice.app/Contents/MacOS/soffice"
    if sys.platform.startswith("win"):
        for c in (r"C:\Program Files\LibreOffice\program\soffice.exe", r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
            if Path(c).is_file():
                return c
    return None


def find_chrome() -> str | None:
    cands = [os.environ.get("DOCGATE_CHROME"), "google-chrome", "google-chrome-stable", "chromium", "chromium-browser",
             "chrome", "msedge"]
    if sys.platform == "darwin":
        cands += ["/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
                  "/Applications/Chromium.app/Contents/MacOS/Chromium"]
    if sys.platform.startswith("win"):
        for base in (os.environ.get("PROGRAMFILES", r"C:\Program Files"), os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)"),
                     os.environ.get("LOCALAPPDATA", "")):
            if base:
                cands += [str(Path(base) / "Google/Chrome/Application/chrome.exe"),
                          str(Path(base) / "Microsoft/Edge/Application/msedge.exe")]
    for c in cands:
        if c and (shutil.which(c) or Path(c).is_file()):
            return shutil.which(c) or c
    return None


def engine_status() -> dict:
    return {"libreoffice": bool(find_soffice()), "chrome_or_chromium": bool(find_chrome()),
            "pymupdf": pymupdf.__doc__.split(":")[0] if pymupdf.__doc__ else "pymupdf"}


def _run(cmd: list[str], timeout: int, env: dict | None = None, cwd: str | None = None) -> subprocess.CompletedProcess:
    kw: dict[str, Any] = {}
    if os.name == "posix":
        kw["start_new_session"] = True
    proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, stdin=subprocess.DEVNULL,
                            env=env, cwd=cwd, **kw)
    try:
        out, err = proc.communicate(timeout=timeout)
    except subprocess.TimeoutExpired:
        try:
            if os.name == "posix":
                os.killpg(proc.pid, signal.SIGKILL)
            else:
                subprocess.run(["taskkill", "/F", "/T", "/PID", str(proc.pid)], capture_output=True)
                proc.kill()
        except OSError:
            pass
        proc.communicate()
        raise DocGateError("render_timeout", f"Rendering exceeded {timeout}s.", "Try a smaller document or raise DOCGATE_RENDER_TIMEOUT.")
    return subprocess.CompletedProcess(cmd, proc.returncode, out, err)


_LO_PROFILE_ITEMS = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="DisableMacrosExecution" oor:op="fuse"><value>true</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="DisableActiveContent" oor:op="fuse"><value>true</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="BlockUntrustedRefererLinks" oor:op="fuse"><value>true</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="RemovePersonalInfoOnSaving" oor:op="fuse"><value>true</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="ODFRecalcMode" oor:op="fuse"><value>0</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Misc"><prop oor:name="UseLocking" oor:op="fuse"><value>false</value></prop></item>
</oor:items>
"""


def _lo_convert(src: Path, outdir: Path, target: str, workdir: Path) -> Path:
    soffice = find_soffice()
    if not soffice:
        raise DocGateError("libreoffice_missing", "LibreOffice (soffice) was not found.",
                           "Install LibreOffice (e.g. 'apt install libreoffice', 'brew install --cask libreoffice') or set DOCGATE_SOFFICE.")
    profile = workdir / "lo_profile"
    (profile / "user").mkdir(parents=True, exist_ok=True)
    (profile / "user" / "registrymodifications.xcu").write_text(_LO_PROFILE_ITEMS, encoding="utf-8")
    outdir.mkdir(parents=True, exist_ok=True)
    # copy input to a neutral name so odd filenames never reach the command line semantics
    safe_in = workdir / ("input" + src.suffix.lower())
    if not safe_in.exists():
        shutil.copyfile(src, safe_in)
    cmd = [soffice, f"-env:UserInstallation={profile.resolve().as_uri()}", "--headless", "--invisible", "--norestore",
           "--nolockcheck", "--nodefault", "--nofirststartwizard", "--convert-to", target, "--outdir", str(outdir),
           str(safe_in)]
    env = dict(os.environ)
    env["SAL_DISABLE_OPENCL"] = "1"
    r = _run(cmd, RENDER_TIMEOUT, env=env, cwd=str(workdir))
    produced = outdir / ("input." + target.split(":")[0])
    if not produced.is_file():
        raise DocGateError("render_failed", "LibreOffice could not convert this document.",
                           "Check that the file opens in LibreOffice and is not corrupt or password-protected.")
    return produced


# --------------------------------------------------------------------------- HTML sanitising (SSRF guard)
_URL_ATTRS = {"src", "href", "srcset", "poster", "data", "background", "action", "formaction", "xlink:href", "cite",
              "manifest", "codebase", "longdesc", "usemap", "profile"}
_DROP_TAGS = {"script", "iframe", "frame", "frameset", "object", "embed", "applet", "base", "link", "meta", "form",
              "portal", "audio", "video", "noscript", "template"}
_VOID = {"area", "br", "col", "hr", "img", "input", "source", "track", "wbr", "meta", "link", "base", "embed"}


def _local_ref_ok(url: str, base_dir: Path) -> str | None:
    """Return a safe file URI for a local relative/file reference inside base_dir, else None."""
    u = url.strip().strip("'\"")
    if not u or u.startswith("#"):
        return u
    low = u.lower()
    if low.startswith("data:"):
        if re.match(r"^data:image/(png|jpe?g|gif|webp|bmp)[;,]", low):
            return u
        if low.startswith("data:image/svg+xml"):
            payload = u.split(",", 1)[1] if "," in u else ""
            try:
                raw = base64.b64decode(payload) if ";base64" in low.split(",", 1)[0] else unquote(payload).encode()
            except Exception:
                return None
            return u if _svg_bytes_safe(raw) else None
        return None
    parts = urlsplit(u)
    if parts.scheme and parts.scheme.lower() != "file":
        return None
    if parts.scheme.lower() == "file":
        if parts.netloc not in ("", "localhost"):
            return None
        p = Path(unquote(parts.path))
    else:
        if u.startswith("//") or u.startswith("\\\\"):
            return None
        p = Path(unquote(parts.path))
        if not p.is_absolute():
            p = base_dir / p
    try:
        rp = p.resolve(strict=True)
        bd = base_dir.resolve()
    except (OSError, RuntimeError):
        return None
    if not (rp == bd or bd in rp.parents) or not rp.is_file():
        return None
    roots = allowed_roots()
    if not _within(rp, roots):
        return None
    if rp.suffix.lower() not in _ASSET_EXTS:
        return None
    if rp.suffix.lower() == ".svg" and not _svg_is_safe(rp):
        return None
    return rp.as_uri()


_ASSET_EXTS = {".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp", ".svg", ".css",
               ".woff", ".woff2", ".ttf", ".otf"}


def _svg_is_safe(p: Path) -> bool:
    try:
        data = p.read_bytes()[:2_000_000]
    except OSError:
        return False
    return _svg_bytes_safe(data)


def _svg_bytes_safe(data: bytes) -> bool:
    if _DOCTYPE.search(data):
        return False
    low = data.lower()
    if b"<script" in low or b"javascript:" in low:
        return False
    for m in re.finditer(rb"""(?:href|xlink:href|src)\s*=\s*["']([^"']+)["']""", low):
        v = m.group(1).strip()
        if not (v.startswith(b"#") or v.startswith(b"data:image/")):
            return False
    for m in re.finditer(rb"""url\(\s*["']?([^"')]+)""", low):
        v = m.group(1).strip()
        if not (v.startswith(b"#") or v.startswith(b"data:image/")):
            return False
    return True


_CSS_URL = re.compile(r"url\(\s*([^)]*?)\s*\)", re.I)
_CSS_IMPORT = re.compile(r"@import\s+[^;]+;?", re.I)


def _decode_css_escapes(css: str) -> str:
    def h(m: re.Match) -> str:
        try:
            cp = int(m.group(1), 16)
        except ValueError:
            return ""
        return chr(cp) if 0 < cp < 0x110000 else ""
    css = re.sub(r"\\([0-9a-fA-F]{1,6})\s?", h, css)
    css = re.sub(r"\\([^0-9a-fA-F\n])", r"\1", css)
    return css


def _sanitize_css(css: str, base_dir: Path, blocked: list[str]) -> str:
    css = re.sub(r"/\*.*?\*/", "", css, flags=re.S)
    css = _decode_css_escapes(css)
    css = _CSS_IMPORT.sub("", css)
    css = re.sub(r"expression\s*\(", "(", css, flags=re.I)

    def rep(m: re.Match) -> str:
        ok = _local_ref_ok(html_mod.unescape(m.group(1)), base_dir)
        if ok is None:
            blocked.append(m.group(1)[:80])
            return "none"
        return f'url("{ok}")'
    return _CSS_URL.sub(rep, css)


class _Sanitizer(HTMLParser):
    def __init__(self, base_dir: Path):
        super().__init__(convert_charrefs=False)
        self.base_dir = base_dir
        self.out: list[str] = []
        self.skip_depth = 0
        self.skip_tag: str | None = None
        self.blocked: list[str] = []
        self.in_style = False

    def handle_decl(self, decl):
        if decl.lower().startswith("doctype"):
            self.out.append("<!doctype html>")

    def handle_starttag(self, tag, attrs):
        tag = tag.lower()
        if self.skip_depth:
            if tag == self.skip_tag:
                self.skip_depth += 1
            return
        if tag in _DROP_TAGS and not (tag == "meta" and any(k.lower() == "charset" for k, _ in attrs)):
            if tag == "meta" and any(k.lower() == "http-equiv" for k, _ in attrs):
                return
            if tag not in _VOID:
                self.skip_depth, self.skip_tag = 1, tag
            return
        pieces = [tag]
        for k, v in attrs:
            kl = k.lower()
            if kl.startswith("on") or kl in {"srcdoc", "ping", "http-equiv", "integrity", "nonce"}:
                continue
            if v is None:
                pieces.append(kl)
                continue
            if kl in _URL_ATTRS:
                if kl == "srcset":
                    kept = []
                    for cand in v.split(","):
                        bits = cand.strip().split()
                        if not bits:
                            continue
                        ok = _local_ref_ok(bits[0], self.base_dir)
                        if ok is None:
                            self.blocked.append(bits[0][:80])
                        else:
                            kept.append(" ".join([ok] + bits[1:]))
                    if not kept:
                        continue
                    v = ", ".join(kept)
                else:
                    ok = _local_ref_ok(v, self.base_dir)
                    if ok is None:
                        self.blocked.append(v[:80])
                        continue
                    v = ok
            elif kl == "style":
                v = _sanitize_css(v, self.base_dir, self.blocked)
            pieces.append(f'{kl}="{html_mod.escape(v, quote=True)}"')
        self.out.append("<" + " ".join(pieces) + ("/>" if tag in _VOID else ">"))
        if tag == "style":
            self.in_style = True

    def handle_startendtag(self, tag, attrs):
        self.handle_starttag(tag, attrs)
        if self.skip_depth and tag.lower() == self.skip_tag and tag.lower() not in _VOID:
            self.skip_depth = 0

    def handle_endtag(self, tag):
        tag = tag.lower()
        if self.skip_depth:
            if tag == self.skip_tag:
                self.skip_depth -= 1
                if self.skip_depth == 0:
                    self.skip_tag = None
            return
        if tag in _DROP_TAGS or tag in _VOID:
            return
        if tag == "style":
            self.in_style = False
        self.out.append(f"</{tag}>")

    def handle_data(self, data):
        if self.skip_depth:
            return
        if self.in_style:
            data = _sanitize_css(data, self.base_dir, self.blocked)
        self.out.append(data)

    def handle_entityref(self, name):
        if not self.skip_depth:
            self.out.append(f"&{name};")

    def handle_charref(self, name):
        if not self.skip_depth:
            self.out.append(f"&#{name};")

    def handle_comment(self, data):
        pass


def sanitize_html(src: Path) -> tuple[str, list[str]]:
    raw = src.read_bytes()
    m = re.search(rb"charset\s*=\s*[\"']?([A-Za-z0-9_\-]+)", raw[:4096], re.I)
    enc = (m.group(1).decode("ascii", "ignore") if m else "utf-8") or "utf-8"
    try:
        text = raw.decode(enc, errors="replace")
    except LookupError:
        text = raw.decode("utf-8", errors="replace")
    s = _Sanitizer(src.parent)
    s.feed(text)
    s.close()
    out = "".join(s.out)
    if "<meta charset" not in out.lower():
        out = '<meta charset="utf-8">' + out
    csp = ('<meta http-equiv="Content-Security-Policy" content="default-src \'none\'; img-src file: data:; '
           'style-src \'unsafe-inline\' file:; font-src file: data:; script-src \'unsafe-inline\'; media-src \'none\'; '
           'frame-src \'none\'; connect-src \'none\'; object-src \'none\'">')
    if re.search(r"<head[^>]*>", out, re.I):
        out = re.sub(r"(<head[^>]*>)", lambda mm: mm.group(1) + csp, out, count=1, flags=re.I)
    else:
        out = csp + out
    return out, s.blocked


_PROBE_ID = "dgprobe"
_PROBE_JS = """<script>
window.addEventListener('load', function () {
  try {
    var out = [];
    var w = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
    var n;
    while ((n = w.nextNode())) {
      var t = n.textContent.trim();
      if (!t) continue;
      var pe = n.parentElement;
      if (!pe || pe.id === 'dgprobe' || pe.closest('script,style,noscript,template')) continue;
      var cs = getComputedStyle(pe);
      if (cs.visibility === 'hidden' || cs.display === 'none') continue;
      var rg = document.createRange(); rg.selectNodeContents(n);
      var rects = rg.getClientRects();
      for (var i = 0; i < rects.length; i++) {
        var r = rects[i];
        if (r.width <= 0 || r.height <= 0) continue;
        out.push([encodeURIComponent(t.slice(0, 40)), (r.left + scrollX).toFixed(1), (r.top + scrollY).toFixed(1),
                  (r.right + scrollX).toFixed(1), (r.bottom + scrollY).toFixed(1)].join('|'));
      }
    }
    var pre = document.createElement('pre'); pre.id = 'dgprobe';
    pre.textContent = out.join('\\n') + '\\nVIEW|' + Math.max(document.documentElement.clientWidth, window.innerWidth - 20);
    document.body.appendChild(pre);
  } catch (e) {}
});
</script>"""


def _page_css_width(html: str) -> tuple[float, float]:
    """Estimate print page width/height in CSS px from @page size (default Letter)."""
    sizes = {"a3": (297, 420), "a4": (210, 297), "a5": (148, 210), "letter": (215.9, 279.4), "legal": (215.9, 355.6),
             "tabloid": (279.4, 431.8)}
    w_mm, h_mm = sizes["letter"]
    m = re.search(r"@page[^{]*\{[^}]*size\s*:\s*([^;}]+)", html, re.I)
    if m:
        val = m.group(1).strip().lower()
        land = "landscape" in val
        named = next((k for k in sizes if re.search(rf"\b{k}\b", val)), None)
        if named:
            w_mm, h_mm = sizes[named]
        else:
            nums = re.findall(r"([\d.]+)\s*(mm|cm|in|px|pt)", val)
            if len(nums) >= 2:
                def to_mm(v, u):
                    v = float(v)
                    return {"mm": v, "cm": v * 10, "in": v * 25.4, "px": v * 25.4 / 96, "pt": v * 25.4 / 72}[u]
                w_mm, h_mm = to_mm(*nums[0]), to_mm(*nums[1])
            if "portrait" in val:
                land = False
        if land:
            w_mm, h_mm = h_mm, w_mm
    return w_mm / 25.4 * 96, h_mm / 25.4 * 96


def _chrome_print(chrome: str, workdir: Path, html_uri: str, pdf: Path, attempts: int = 4) -> None:
    """Headless Chrome print-to-PDF is occasionally flaky (hangs); retry with a fresh profile."""
    per = max(20, min(RENDER_TIMEOUT, 45))
    last = None
    for k in range(attempts):
        if pdf.exists():
            pdf.unlink()
        prof = workdir / f"chrome_profile_{k}"
        cmd = [c for c in _chrome_base(chrome, workdir) if not c.startswith("--user-data-dir")]
        cmd += [f"--user-data-dir={prof}", "--no-pdf-header-footer", f"--print-to-pdf={pdf}", html_uri]
        try:
            _run(cmd, per, env=_chrome_env(), cwd=str(workdir))
        except DocGateError as e:
            last = e
        if pdf.is_file() and pdf.stat().st_size > 0:
            return
    if last is not None and last.code == "render_timeout":
        raise DocGateError("render_timeout", f"Chrome did not finish printing the HTML after {attempts} attempts.",
                           "Retry, or convert the HTML to PDF and lint the PDF.")
    raise DocGateError("render_failed", "Chrome could not render this HTML to PDF.")


def _chrome_env() -> dict:
    # On some Linux hosts headless Chrome never exits when a session D-Bus address is set.
    env = dict(os.environ)
    env.pop("DBUS_SESSION_BUS_ADDRESS", None)
    return env


def _chrome_base(chrome: str, workdir: Path) -> list[str]:
    return [chrome, "--headless=new", "--disable-gpu", "--no-first-run", "--no-default-browser-check",
            "--disable-extensions", "--disable-background-networking", "--disable-sync", "--disable-component-update",
            "--disable-domain-reliability", "--no-pings", "--safebrowsing-disable-auto-update",
            "--disable-features=Translate,OptimizationHints,MediaRouter",
            ]
    return [chrome, "--headless=new", "--disable-gpu", "--no-first-run", "--no-default-browser-check",
            "--disable-extensions", "--disable-background-networking", "--disable-sync", "--disable-component-update",
            "--disable-domain-reliability", "--no-pings", "--safebrowsing-disable-auto-update",
            "--disable-features=Translate,OptimizationHints,MediaRouter",
            ]


def _weasy_fetcher(base_dir: Path):
    """WeasyPrint URL fetcher: only local files inside the HTML folder (already vetted by the sanitizer) and data: images."""
    from weasyprint.urls import URLFetcher  # type: ignore

    class _F(URLFetcher):
        pass

    def fetch(url, *a, **kw):
        parts = urlsplit(url)
        if parts.scheme == "data":
            if not url.lower().startswith(("data:image/", "data:font/", "data:application/font", "data:application/x-font")):
                raise ValueError("blocked data url")
            return URLFetcher()(url)
        if parts.scheme != "file" or parts.netloc not in ("", "localhost"):
            raise ValueError("blocked non-local url")
        rp = Path(unquote(parts.path)).resolve()
        bd = base_dir.resolve()
        if not (rp == bd or bd in rp.parents) or rp.suffix.lower() not in _ASSET_EXTS or not rp.is_file():
            raise ValueError("blocked local path")
        if rp.suffix.lower() == ".svg" and not _svg_is_safe(rp):
            raise ValueError("blocked svg")
        roots = allowed_roots()
        if not _within(rp, roots):
            raise ValueError("blocked by allow-list")
        return URLFetcher(allowed_protocols=("file",))(url)
    return fetch


def _html_to_pdf(clean: str, src: Path, workdir: Path, render_html: Path, pdf: Path) -> str:
    """Render sanitized HTML to PDF. Default: WeasyPrint (stable, pure-python). Fallbacks: LibreOffice, Chrome."""
    pref = os.environ.get("DOCGATE_HTML_RENDERER", "auto").lower()
    errors = []
    order = [pref] if pref in ("weasyprint", "libreoffice", "chrome") else ["weasyprint", "libreoffice"]
    for eng in order:
        try:
            if pdf.exists():
                pdf.unlink()
            if eng == "weasyprint":
                import weasyprint  # type: ignore
                weasyprint.HTML(string=clean, base_url=src.parent.as_uri() + "/",
                                url_fetcher=_weasy_fetcher(src.parent)).write_pdf(str(pdf))
            elif eng == "libreoffice":
                # LibreOffice ignores absolute CSS positioning; only a fallback
                lo_in = workdir / "lo_html"
                lo_in.mkdir(exist_ok=True)
                f = lo_in / "input.html"
                f.write_text(clean, encoding="utf-8")
                out = _lo_convert(f, lo_in / "out", "pdf:writer_web_pdf_Export", workdir)
                shutil.copyfile(out, pdf)
            elif eng == "chrome":
                chrome = find_chrome()
                if not chrome:
                    raise DocGateError("chrome_missing", "Chrome not found")
                _chrome_print(chrome, workdir, render_html.as_uri(), pdf)
            if pdf.is_file() and pdf.stat().st_size > 0:
                return eng
        except DocGateError as e:
            errors.append(f"{eng}:{e.code}")
        except ImportError:
            errors.append(f"{eng}:missing")
        except Exception as e:
            errors.append(f"{eng}:{type(e).__name__}")
    raise DocGateError("render_failed", "HTML could not be rendered to PDF (" + ", ".join(errors) + ").",
                       "Install WeasyPrint ('pip install weasyprint') or LibreOffice.")


def _render_html(src: Path, workdir: Path) -> tuple[Path, list[dict], list[str], str]:
    clean, blocked = sanitize_html(src)
    page_w, page_h = _page_css_width(clean)
    site = workdir / "site"
    site.mkdir(exist_ok=True)
    render_html = site / "render.html"
    render_html.write_text(clean, encoding="utf-8")
    pdf = workdir / "render.pdf"
    renderer = _html_to_pdf(clean, src, workdir, render_html, pdf)
    # layout probe: DOM text rects at the print page width (screen media) to catch clipped/off-page text.
    # Chrome --dump-dom is reliable; the probe is best-effort and never fails the lint.
    probe_items: list[dict] = []
    chrome = find_chrome()
    if chrome:
        try:
            probe_html = site / "probe.html"
            probe_id = "dg" + secrets.token_hex(8)
            probe_html.write_text(clean + _PROBE_JS.replace("dgprobe", probe_id), encoding="utf-8")
            r2 = _run(_chrome_base(chrome, workdir) + [f"--window-size={int(round(page_w))},{int(round(page_h))}",
                                                       "--dump-dom", probe_html.as_uri()],
                      40, env=_chrome_env(), cwd=str(workdir))
            dom = r2.stdout.decode("utf-8", "replace")
            found = re.findall(r'<pre id="' + probe_id + r'">(.*?)</pre>', dom, re.S)
            m = found[-1] if found else None
            if m:
                lines = html_mod.unescape(m).splitlines()
                view_w = page_w
                for ln in lines:
                    if ln.startswith("VIEW|"):
                        try:
                            view_w = float(ln.split("|")[1])
                        except ValueError:
                            pass
                for ln in lines:
                    parts = ln.split("|")
                    if len(parts) != 5:
                        continue
                    try:
                        t = unquote(parts[0])
                        x0, y0, x1, y1 = (float(v) for v in parts[1:])
                    except ValueError:
                        continue
                    probe_items.append({"text": t, "x0": x0, "y0": y0, "x1": x1, "y1": y1, "view_w": view_w})
        except Exception:
            probe_items = []
    return pdf, probe_items, blocked, renderer


# --------------------------------------------------------------------------- rendering entry
class Rendered:
    def __init__(self, pdf: Path, fmt: str, workdir: Path, probe: list[dict] | None = None,
                 blocked: list[str] | None = None, source: Path | None = None):
        self.pdf, self.fmt, self.workdir = pdf, fmt, workdir
        self.probe = probe or []
        self.blocked = blocked or []
        self.source = source
        self.renderer = None


def render_to_pdf(src: Path, workdir: Path) -> Rendered:
    ext = _sniff(src)
    if ext in OOXML_EXTS:
        check_zip_safety(src)
    if ext == ".pdf":
        dst = workdir / "render.pdf"
        shutil.copyfile(src, dst)
        return Rendered(dst, "pdf", workdir, source=src)
    if ext == ".html":
        pdf, probe, blocked, renderer = _render_html(src, workdir)
        r = Rendered(pdf, "html", workdir, probe, blocked, src)
        r.renderer = renderer
        return r
    pdf = _lo_convert(src, workdir / "lo_out", "pdf", workdir)
    return Rendered(pdf, ext[1:], workdir, source=src)


def _open_pdf(pdf: Path) -> pymupdf.Document:
    try:
        doc = pymupdf.open(pdf)
    except Exception:
        raise DocGateError("invalid_file", "Rendered PDF could not be opened.")
    if doc.needs_pass:
        raise DocGateError("encrypted_file", "Password-protected PDFs are not supported.", "Remove the password and retry.")
    if doc.page_count > MAX_PAGES:
        raise DocGateError("too_many_pages", f"Document has {doc.page_count} pages (limit {MAX_PAGES}).",
                           "Split the document or raise DOCGATE_MAX_PAGES.")
    if doc.page_count == 0:
        raise DocGateError("invalid_file", "Document has no pages.")
    return doc


# --------------------------------------------------------------------------- geometry helpers
def _inter(a, b) -> tuple[float, float]:
    w = min(a[2], b[2]) - max(a[0], b[0])
    h = min(a[3], b[3]) - max(a[1], b[1])
    return max(0.0, w), max(0.0, h)


def _union(a, b):
    return (min(a[0], b[0]), min(a[1], b[1]), max(a[2], b[2]), max(a[3], b[3]))


def _r(v: float, nd: int = 1) -> float:
    return round(float(v), nd)


def _bbox_list(b) -> list[float]:
    return [_r(v) for v in b]


def vision_tokens(w_px: int, h_px: int) -> int:
    """Estimate high-detail vision tokens: 85 base + 170 per 512px tile."""
    return 85 + 170 * math.ceil(max(1, w_px) / 512) * math.ceil(max(1, h_px) / 512)


# --------------------------------------------------------------------------- text line extraction
def _page_lines(page: pymupdf.Page) -> list[dict]:
    lines: list[dict] = []
    d = page.get_text("rawdict")
    for bi, b in enumerate(d["blocks"]):
        if b.get("type") != 0:
            continue
        for li, ln in enumerate(b["lines"]):
            chars = []
            fonts = set()
            size = 0.0
            color = 0
            alpha = 255
            for s in ln["spans"]:
                fonts.add(s.get("font", ""))
                size = max(size, s.get("size", 0))
                color = s.get("color", 0)
                alpha = s.get("alpha", 255)
                for c in s["chars"]:
                    chars.append((c["c"], tuple(c["bbox"]), tuple(c["origin"])))
            text = "".join(c[0] for c in chars)
            if not text.strip():
                continue
            vis = [c for c in chars if c[0].strip()]
            if not vis:
                continue
            gb = (min(c[1][0] for c in vis), min(c[1][1] for c in vis), max(c[1][2] for c in vis), max(c[1][3] for c in vis))
            base = sum(c[2][1] for c in vis) / len(vis)
            direction = tuple(ln.get("dir", (1, 0)))
            lines.append({"block": bi, "line": li, "text": text, "bbox": tuple(ln["bbox"]), "gb": gb, "baseline": base,
                          "size": size or (ln["bbox"][3] - ln["bbox"][1]), "fonts": fonts, "color": color,
                          "alpha": alpha, "dir": direction, "chars": chars, "wmode": ln.get("wmode", 0)})
    return lines


def _core(ln: dict) -> tuple[float, float, float, float]:
    """Glyph core band: trims ascender/descender padding so adjacent lines don't look overlapping."""
    x0, _, x1, _ = ln["gb"]
    s = ln["size"]
    b = ln["baseline"]
    if ln["wmode"] == 0 and abs(ln["dir"][0] - 1.0) < 0.01:
        return (x0, b - 0.72 * s, x1, b + 0.18 * s)
    return tuple(ln["gb"])


def _ink_mask(page: pymupdf.Page, dpi: int = RENDER_DPI):
    pix = page.get_pixmap(dpi=dpi, colorspace=pymupdf.csGRAY, alpha=False)
    import numpy as np  # optional
    arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width)
    return arr, dpi / 72.0


def _contrast_ratio(bg: float, fg: float) -> float:
    def lum(g):
        c = g / 255.0
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    l1, l2 = lum(bg), lum(fg)
    return (max(l1, l2) + 0.05) / (min(l1, l2) + 0.05)


def _region_stats(arr, scale: float, box) -> dict:
    h, w = arr.shape
    x0 = max(0, int(math.floor(box[0] * scale))); y0 = max(0, int(math.floor(box[1] * scale)))
    x1 = min(w, int(math.ceil(box[2] * scale))); y1 = min(h, int(math.ceil(box[3] * scale)))
    if x1 <= x0 or y1 <= y0:
        return {"ink": 0.0, "contrast": None, "pixels": 0}
    reg = arr[y0:y1, x0:x1]
    import numpy as np
    # background = modal (median) gray; ink = pixels far from background
    bg = float(np.median(reg))
    diff = np.abs(reg.astype(np.int16) - int(bg))
    strong = diff > 60
    spread = int(reg.max()) - int(reg.min()) if reg.size else 0
    faint = int(strong.sum()) <= 5
    if not faint:
        ink_mask = strong
        ink = float(ink_mask.mean())
        inkpx = reg[ink_mask]
        contrast = None
        if inkpx.size > 5:
            fg = float(np.median(inkpx))
            contrast = _contrast_ratio(bg, fg)
        return {"ink": ink, "contrast": contrast, "pixels": int(reg.size), "bg": bg, "spread": spread,
                "faint": False}
    # No strong ink: either faint/invisible text, or no text ink at all. The median of faint ink is pulled
    # towards the background by anti-aliased edge pixels (small text), which underestimates contrast, so use
    # the 5th/95th percentile on the side farther from the background as the foreground estimate.
    ink_mask = diff > FAINT_INK_DIFF
    ink = float(ink_mask.mean())
    faint_px = reg[ink_mask]
    if faint_px.size > 0:
        # Sparse glyphs (e.g. 7 pt '...', widely spaced letters) cover less than 5% of their box, so the
        # percentiles of the whole region fall on the background. Estimate the foreground from the faint
        # ink pixels themselves, using the side farther from the background and a high quantile so that
        # anti-aliased edge pixels do not pull it towards the background.
        darker = faint_px[faint_px < bg]
        lighter = faint_px[faint_px > bg]
        if darker.size >= lighter.size:
            fg = float(np.percentile(darker, 15)) if darker.size else bg
        else:
            fg = float(np.percentile(lighter, 85)) if lighter.size else bg
    else:
        fg = bg  # flat region: text colour equals its background
    contrast = _contrast_ratio(bg, fg)
    return {"ink": ink, "contrast": contrast, "pixels": int(reg.size), "bg": bg, "spread": spread,
            "faint": True}


# --------------------------------------------------------------------------- source-level checks
_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"


def _pptx_source(src: Path) -> dict:
    info: dict[str, Any] = {"fonts": set(), "offslide": []}
    try:
        with zipfile.ZipFile(src) as zf:
            names = zf.namelist()
            pres = ET.fromstring(zf.read("ppt/presentation.xml"))
            sz = pres.find(f"{_P}sldSz")
            sw, sh = int(sz.get("cx")), int(sz.get("cy"))
            info["slide_size"] = (sw, sh)
            slides = sorted([n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n)],
                            key=lambda n: int(re.search(r"(\d+)\.xml$", n).group(1)))
            for idx, n in enumerate(slides, start=1):
                root = ET.fromstring(zf.read(n))
                for el in root.iter():
                    if el.tag in (f"{_A}latin", f"{_A}ea", f"{_A}cs") and el.get("typeface"):
                        tf = el.get("typeface")
                        if not tf.startswith("+"):
                            info["fonts"].add(tf)
                spTree = root.find(f"{_P}cSld/{_P}spTree")
                if spTree is None:
                    continue
                for sp in list(spTree):
                    if sp.tag not in (f"{_P}sp", f"{_P}pic", f"{_P}graphicFrame", f"{_P}cxnSp"):
                        continue
                    xfrm = sp.find(f".//{_A}xfrm")
                    if xfrm is None:
                        continue
                    off, ext = xfrm.find(f"{_A}off"), xfrm.find(f"{_A}ext")
                    if off is None or ext is None:
                        continue
                    x, y, cx, cy = int(off.get("x")), int(off.get("y")), int(ext.get("cx")), int(ext.get("cy"))
                    txt = "".join(t.text or "" for t in sp.iter(f"{_A}t")).strip()
                    out = []
                    tol = 12700  # 1pt
                    if x < -tol: out.append("left")
                    if y < -tol: out.append("top")
                    if x + cx > sw + tol: out.append("right")
                    if y + cy > sh + tol: out.append("bottom")
                    if out:
                        info["offslide"].append({"slide": idx, "sides": out, "has_text": bool(txt),
                                                 "text": txt[:60],
                                                 "box_pt": [_r(x / 12700), _r(y / 12700), _r((x + cx) / 12700), _r((y + cy) / 12700)]})
    except DocGateError:
        raise
    except Exception:
        pass
    return info


def _docx_fonts(src: Path) -> set[str]:
    fonts: set[str] = set()
    try:
        with zipfile.ZipFile(src) as zf:
            for n in zf.namelist():
                if n.startswith("word/") and n.endswith(".xml"):
                    root = ET.fromstring(zf.read(n))
                    for el in root.iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rFonts"):
                        for k in ("ascii", "hAnsi", "eastAsia", "cs"):
                            v = el.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}" + k)
                            if v:
                                fonts.add(v)
    except Exception:
        pass
    return fonts


def _installed_fonts() -> set[str] | None:
    fc = shutil.which("fc-list")
    if not fc:
        return None
    try:
        r = subprocess.run([fc, ":", "family"], capture_output=True, timeout=20)
        fams = set()
        for ln in r.stdout.decode("utf-8", "replace").splitlines():
            for f in ln.split(","):
                fams.add(f.strip().lower())
        return fams
    except Exception:
        return None


_FONT_EQUIV = {  # metric-compatible / common substitutions that render fine
    "calibri": {"carlito"}, "cambria": {"caladea"}, "arial": {"arimo", "liberation sans"},
    "times new roman": {"tinos", "liberation serif"}, "courier new": {"cousine", "liberation mono"},
    "malgun gothic": {"noto sans cjk kr", "noto sans kr", "nanumgothic"}, "맑은 고딕": {"noto sans cjk kr", "nanumgothic"},
    "gulim": {"noto sans cjk kr", "nanumgothic"}, "dotum": {"noto sans cjk kr", "nanumgothic"},
    "batang": {"noto serif cjk kr", "nanummyeongjo"}, "nanum gothic": {"nanumgothic"},
    "segoe ui": {"selawik"}, "helvetica": {"arial", "arimo", "nimbus sans"}, "aptos": {"carlito"},
}


def _missing_source_fonts(fonts: set[str]) -> list[str]:
    inst = _installed_fonts()
    if inst is None:
        return []
    missing = []
    for f in sorted(fonts):
        fl = f.lower()
        if fl in inst:
            continue
        eq = _FONT_EQUIV.get(fl, set())
        if eq & inst:
            continue
        missing.append(f)
    return missing


# --------------------------------------------------------------------------- page analysis
_TOFU_CHARS = {"\ufffd", "\u25a1", "\u25af"}


def _is_replacement(ch: str, font: str = "") -> bool:
    o = ord(ch)
    return ch in _TOFU_CHARS or (o < 32 and ch not in "\t\n\r") or o == 0x7f or (0xE000 <= o <= 0xF8FF and "noto" not in font.lower())


def _analyze_page(page: pymupdf.Page, pno: int, fmt: str, opts: dict, arr_cache: dict) -> tuple[list[dict], dict]:
    issues: list[dict] = []
    pr = page.rect
    W, H = pr.width, pr.height
    lines = _page_lines(page)
    try:
        arr, scale = _ink_mask(page)
    except Exception:
        arr, scale = None, 1.0
    drawings = []
    try:
        drawings = page.get_drawings()
    except Exception:
        pass
    images = []
    try:
        images = [tuple(i["bbox"]) for i in page.get_image_info()]
    except Exception:
        pass

    # ---- blank page
    text_chars = sum(len(l["text"].strip()) for l in lines)
    content_ratio = 0.0
    if arr is not None:
        import numpy as np
        import numpy as _np
        _bg = int(_np.median(arr[::4, ::4]))
        content_ratio = float((_np.abs(arr.astype(_np.int16) - _bg) > 24).mean())
    has_visual = bool(images) or any(
        (d.get("fill") is not None and tuple(round(c, 2) for c in (d.get("fill") or (1, 1, 1))) != (1, 1, 1))
        or d.get("color") is not None for d in drawings if (d["rect"].width < W * 0.98 or d["rect"].height < H * 0.98))
    if text_chars == 0 and content_ratio < 0.001 and not has_visual:
        issues.append({"code": "blank_page", "page": pno, "bbox": [0, 0, _r(W), _r(H)],
                       "detail": "Page/slide has no text and no visible content."})
    elif text_chars == 0 and content_ratio < 0.003 and not images and not has_visual:
        issues.append({"code": "blank_page", "page": pno, "bbox": [0, 0, _r(W), _r(H)],
                       "detail": "Page/slide is nearly empty."})

    horiz = [l for l in lines if l["wmode"] == 0 and abs(l["dir"][0] - 1.0) < 0.01]

    # ---- edge clipping / margin overflow
    edge_tol = 1.5
    safe = opts.get("safe_margin_pt")
    for l in lines:
        gb = l["gb"]
        sides = []
        if gb[0] < pr.x0 + edge_tol: sides.append("left")
        if gb[1] < pr.y0 + edge_tol: sides.append("top")
        if gb[2] > pr.x1 - edge_tol: sides.append("right")
        if gb[3] > pr.y1 - edge_tol: sides.append("bottom")
        if sides:
            issues.append({"code": "edge_clipping", "page": pno, "bbox": _bbox_list(_clip_to(gb, pr)),
                           "text": l["text"][:80], "sides": sides,
                           "detail": f"Text is at or beyond the page edge ({', '.join(sides)}); it may be cut off."})
            continue
        if safe:
            ms = []
            if gb[0] < pr.x0 + safe: ms.append("left")
            if gb[2] > pr.x1 - safe: ms.append("right")
            if gb[1] < pr.y0 + safe * 0.5: ms.append("top")
            if gb[3] > pr.y1 - safe * 0.5: ms.append("bottom")
            if ms and not _is_page_number(l, pr):
                issues.append({"code": "margin_overflow", "page": pno, "bbox": _bbox_list(gb), "text": l["text"][:80],
                               "sides": ms, "detail": f"Text is closer than {safe}pt to the page edge ({', '.join(ms)})."})

    # ---- text overlap
    n = len(horiz)
    pairs = []
    for i in range(n):
        for j in range(i + 1, n):
            a, b = horiz[i], horiz[j]
            ca, cb = _core(a), _core(b)
            iw, ih = _inter(ca, cb)
            if iw <= 0 or ih <= 0:
                continue
            min_h = min(ca[3] - ca[1], cb[3] - cb[1])
            min_w = min(ca[2] - ca[0], cb[2] - cb[0])
            if min_h <= 0 or min_w <= 0:
                continue
            if ih < 0.35 * min_h or iw < min(0.3 * min_w, 6.0):
                continue
            # same visual line (super/subscript beside base text, kerning, mixed bold/regular runs)
            size_ratio = min(a["size"], b["size"]) / max(a["size"], b["size"])
            same_line = abs(a["baseline"] - b["baseline"]) < 0.25 * max(a["size"], b["size"])
            if same_line and size_ratio < 0.8:
                continue
            if same_line and iw < 0.25 * min_w:
                continue
            pairs.append((i, j, iw * ih))
    for i, j, area in pairs:
        a, b = horiz[i], horiz[j]
        box = _union(a["gb"], b["gb"])
        issues.append({"code": "text_overlap", "page": pno, "bbox": _bbox_list(box),
                       "text": a["text"][:60], "other_text": b["text"][:60],
                       "detail": "Two text runs overlap each other."})

    # ---- missing font / replacement glyphs
    bad_chars = []
    for l in lines:
        lf = " ".join(l["fonts"])
        for ch, bb, _ in l["chars"]:
            if _is_replacement(ch, lf):
                bad_chars.append((ch, bb, l))
    if bad_chars:
        box = bad_chars[0][1]
        for _, bb, _ in bad_chars[1:]:
            box = _union(box, bb)
        issues.append({"code": "missing_font", "page": pno, "bbox": _bbox_list(box),
                       "count": len(bad_chars),
                       "detail": f"{len(bad_chars)} character(s) rendered as replacement/missing glyphs (tofu)."})

    # ---- low contrast (warning)
    if arr is not None and opts.get("check_contrast", True):
        for l in horiz:
            if len(l["text"].strip()) < 2 or l["alpha"] < 40:
                continue
            st = _region_stats(arr, scale, l["gb"])
            contrast = st["contrast"]
            # Text whose colour equals its background leaves a flat region (no ink at all): contrast 1:1.
            if st.get("faint"):
                # Faint path: the percentile estimate already covers invisible text (contrast ~1.0).
                # Require enough pixels and reasonably opaque text so tiny specks and faded
                # watermark-style text (alpha < 200) are not flagged.
                flag = contrast is not None and st["pixels"] > 5 and l["alpha"] >= 200 and contrast < 1.8
            else:
                flag = contrast is not None and st["ink"] > 0.02 and contrast < 1.8
            if flag:
                issues.append({"code": "low_contrast", "page": pno, "bbox": _bbox_list(l["gb"]), "text": l["text"][:60],
                               "contrast": _r(contrast, 2), "detail": "Text contrast against its background is very low."})

    summary = {"page": pno, "width_pt": _r(W), "height_pt": _r(H), "text_lines": len(lines), "text_chars": text_chars,
               "content_pixel_ratio": _r(content_ratio, 4)}
    return issues, summary


def _clip_to(b, pr):
    return (max(pr.x0, min(b[0], pr.x1)), max(pr.y0, min(b[1], pr.y1)), max(pr.x0, min(b[2], pr.x1)),
            max(pr.y0, min(b[3], pr.y1)))


def _is_page_number(l: dict, pr) -> bool:
    t = l["text"].strip()
    if not re.fullmatch(r"[-–—\s]*\d{1,4}(\s*/\s*\d{1,4})?[-–—\s]*|page\s+\d+(\s+of\s+\d+)?", t, re.I):
        return False
    cy = (l["gb"][1] + l["gb"][3]) / 2
    return cy < pr.y0 + 0.08 * pr.height or cy > pr.y1 - 0.08 * pr.height


def _norm_txt(t: str) -> str:
    return "".join(ch for ch in t if ch.isalnum()).lower()


def _html_probe_issues(probe: list[dict], doc: pymupdf.Document) -> list[dict]:
    """Find HTML text whose DOM box lies outside the page horizontally (clipped or off-page in print)."""
    issues: list[dict] = []
    if not probe or doc.page_count == 0:
        return issues
    # index rendered lines to locate the text in the PDF for crops
    rendered: list[tuple[int, str, tuple]] = []
    for pno in range(doc.page_count):
        for l in _page_lines(doc[pno]):
            rendered.append((pno + 1, _norm_txt(l["text"]), tuple(l["gb"])))
    all_rendered = "".join(r[1] for r in rendered)
    for it in probe:
        vw = it["view_w"] or 1
        if not (it["x0"] < -1.0 or it["x1"] > vw + 1.0):
            continue
        t = " ".join(it["text"].split())
        nt = _norm_txt(t)
        sides = []
        if it["x0"] < -1.0: sides.append("left")
        if it["x1"] > vw + 1.0: sides.append("right")
        k = 72.0 / 96.0
        page_no, bbox = 1, None
        # try to find a rendered line that is a prefix/part of this DOM text
        best = None
        for pno, rt, gb in rendered:
            if len(rt) >= 2 and nt and (nt.startswith(rt) or rt.startswith(nt) or rt in nt):
                best = (pno, gb)
                break
        pr = doc[0].rect
        if best:
            page_no, gb = best
            pr = doc[page_no - 1].rect
            bbox = gb
            # already reported by the PDF edge check?
        else:
            # not rendered (fully clipped / pushed off page): estimate position from DOM coords
            y_pt = it["y0"] * k
            page_h = pr.height
            page_no = min(doc.page_count, int(y_pt // page_h) + 1)
            yy = y_pt - (page_no - 1) * page_h
            pr = doc[page_no - 1].rect
            if "left" in sides and "right" not in sides:
                bbox = (pr.x0, pr.y0 + max(0, yy - 10), pr.x0 + 120, pr.y0 + min(pr.height, yy + (it["y1"] - it["y0"]) * k + 10))
            else:
                bbox = (pr.x1 - 120, pr.y0 + max(0, yy - 10), pr.x1, pr.y0 + min(pr.height, yy + (it["y1"] - it["y0"]) * k + 10))
        bbox = _clip_to(tuple(bbox), pr)
        issues.append({"code": "edge_clipping", "page": page_no, "source": "html_dom",
                       "bbox": _bbox_list(bbox),
                       "text": t[:80], "sides": sides,
                       "dom_box_px": [_r(it["x0"]), _r(it["y0"]), _r(it["x1"]), _r(it["y1"])],
                       "missing_in_pdf": bool(nt) and nt[:12] not in all_rendered,
                       "detail": f"HTML text extends outside the page horizontally ({', '.join(sides)})."})
    return issues


# --------------------------------------------------------------------------- crops
def _save_crops(doc: pymupdf.Document, issues: list[dict], out_dir: Path, stem: str, digest: str, max_crops: int) -> dict:
    order = {"error": 0, "warning": 1, "info": 2}
    cands = [i for i in issues if i.get("bbox") and i["code"] != "blank_page"]
    blanks = [i for i in issues if i["code"] == "blank_page"]
    cands.sort(key=lambda i: (order.get(i["severity"], 3), i["page"]))
    groups: list[dict] = []
    for iss in cands:
        pg = iss["page"]
        b = tuple(iss["bbox"])
        placed = False
        for g in groups:
            if g["page"] != pg:
                continue
            iw, ih = _inter((g["bbox"][0] - 12, g["bbox"][1] - 12, g["bbox"][2] + 12, g["bbox"][3] + 12), b)
            if iw > 0 and ih > 0:
                g["bbox"] = _union(g["bbox"], b)
                g["issues"].append(iss)
                placed = True
                break
        if not placed:
            groups.append({"page": pg, "bbox": b, "issues": [iss]})
    crops = []
    full_tokens = 0
    full_bytes = 0
    page_px: dict[int, tuple[int, int, int]] = {}
    for pno in range(doc.page_count):
        pr = doc[pno].rect
        w = int(round(pr.width * RENDER_DPI / 72)); h = int(round(pr.height * RENDER_DPI / 72))
        pix = doc[pno].get_pixmap(dpi=RENDER_DPI, alpha=False)
        nb = len(pix.tobytes("png"))
        page_px[pno + 1] = (w, h, nb)
        full_tokens += vision_tokens(w, h)
        full_bytes += nb
    crop_tokens = 0
    crop_bytes = 0
    for k, g in enumerate(groups[:max_crops], start=1):
        page = doc[g["page"] - 1]
        pr = page.rect
        b = g["bbox"]
        clip = pymupdf.Rect(max(pr.x0, b[0] - CROP_PAD_PT), max(pr.y0, b[1] - CROP_PAD_PT),
                            min(pr.x1, b[2] + CROP_PAD_PT), min(pr.y1, b[3] + CROP_PAD_PT))
        if clip.width < 4 or clip.height < 4:
            clip = pymupdf.Rect(pr)
        zoom = RENDER_DPI / 72.0
        longest = max(clip.width, clip.height) * zoom
        if longest > CROP_MAX_SIDE:
            zoom *= CROP_MAX_SIDE / longest
        pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=clip, alpha=False)
        codes = sorted({i["code"] for i in g["issues"]})
        name = f"{digest[:8]}_{stem[:40]}_p{g['page']:03d}_{k:02d}_{codes[0]}.png"
        name = re.sub(r"[^\w.\-]+", "_", name)
        path = out_dir / name
        pix.save(str(path))
        nb = path.stat().st_size
        tok = vision_tokens(pix.width, pix.height)
        crop_tokens += tok
        crop_bytes += nb
        rec = {"path": str(path), "page": g["page"], "codes": codes, "bbox_pt": _bbox_list(tuple(clip)),
               "width_px": pix.width, "height_px": pix.height, "bytes": nb, "estimated_vision_tokens": tok}
        crops.append(rec)
        for i in g["issues"]:
            i["crop_path"] = str(path)
    for bl in blanks:
        bl["note"] = "Whole page is blank; no crop generated."
    savings = None
    if full_tokens:
        savings = _r(100.0 * (1 - crop_tokens / full_tokens), 1)
    return {"crops": crops, "crops_omitted": max(0, len(groups) - max_crops),
            "vision_token_estimate": {"method": "85 + 170 * ceil(w/512) * ceil(h/512) per image at %d DPI" % RENDER_DPI,
                                      "full_pages_tokens": full_tokens, "full_pages_png_bytes": full_bytes,
                                      "defect_crops_tokens": crop_tokens, "defect_crops_png_bytes": crop_bytes,
                                      "estimated_tokens_saved_pct": savings}}


def _sha(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def _safe_stem(p: Path) -> str:
    s = re.sub(r"[^\w\-]+", "_", p.stem).strip("_") or "document"
    return s[:60]


# --------------------------------------------------------------------------- public: lint
def lint(file_path: str, output_dir: str | None = None, max_crops: int = 8, safe_margin_pt: float | None = None,
         check_contrast: bool = True, include_xlsx_audit: bool = True) -> dict:
    src = resolve_input(file_path)
    if isinstance(max_crops, bool) or not isinstance(max_crops, int) or not 0 <= max_crops <= 20:
        raise DocGateError("invalid_parameter", "max_crops must be an integer between 0 and 20.")
    if safe_margin_pt is not None and (isinstance(safe_margin_pt, bool) or not isinstance(safe_margin_pt, (int, float))
                                       or not 0 <= float(safe_margin_pt) <= 144):
        raise DocGateError("invalid_parameter", "safe_margin_pt must be a number between 0 and 144.")
    out_dir = resolve_output_dir(src, output_dir) if max_crops > 0 else None
    t0 = time.time()
    digest = _sha(src)
    workdir = Path(tempfile.mkdtemp(prefix="docgate_"))
    try:
        rend = render_to_pdf(src, workdir)
        doc = _open_pdf(rend.pdf)
        fmt = rend.fmt
        opts = {"safe_margin_pt": float(safe_margin_pt) if safe_margin_pt else None, "check_contrast": check_contrast}
        issues: list[dict] = []
        pages: list[dict] = []
        fonts: set[str] = set()
        for pno in range(doc.page_count):
            page = doc[pno]
            iss, summ = _analyze_page(page, pno + 1, fmt, opts, {})
            issues.extend(iss)
            pages.append(summ)
            for f in page.get_fonts():
                fonts.add(re.sub(r"^[A-Z]{6}\+", "", f[3]))
        if fmt == "html":
            issues.extend(_html_probe_issues(rend.probe, doc))
        notes: list[str] = []
        src_fonts: set[str] = set()
        if fmt == "pptx":
            pinfo = _pptx_source(src)
            src_fonts = pinfo.get("fonts", set())
            sw_sh = pinfo.get("slide_size")
            for off in pinfo.get("offslide", []):
                if off["slide"] > doc.page_count:
                    continue
                page = doc[off["slide"] - 1]
                pr = page.rect
                if sw_sh:
                    sx, sy = pr.width / (sw_sh[0] / 12700), pr.height / (sw_sh[1] / 12700)
                else:
                    sx = sy = 1
                bx = off["box_pt"]
                box = _clip_to((bx[0] * sx, bx[1] * sy, bx[2] * sx, bx[3] * sy), pr)
                if box[2] - box[0] < 2 or box[3] - box[1] < 2:
                    # fully outside: crop the nearest edge strip
                    box = (max(pr.x0, pr.x1 - 60) if "right" in off["sides"] else pr.x0,
                           max(pr.y0, pr.y1 - 60) if "bottom" in off["sides"] else pr.y0,
                           pr.x1 if "right" in off["sides"] else min(pr.x1, pr.x0 + 60),
                           pr.y1 if "bottom" in off["sides"] else min(pr.y1, pr.y0 + 60))
                if off["has_text"]:
                    # text already reported by rendered bbox? then skip duplicate
                    dup = any(i["code"] == "edge_clipping" and i["page"] == off["slide"] for i in issues)
                    if dup:
                        continue
                    issues.append({"code": "edge_clipping", "page": off["slide"], "source": "pptx_xml",
                                   "bbox": _bbox_list(box), "sides": off["sides"], "text": off["text"],
                                   "detail": f"Text box extends beyond the slide ({', '.join(off['sides'])}); text may be cut off."})
                else:
                    issues.append({"code": "off_page_object", "page": off["slide"], "source": "pptx_xml",
                                   "bbox": _bbox_list(box), "sides": off["sides"],
                                   "detail": f"Shape/image extends beyond the slide ({', '.join(off['sides'])})."})
        elif fmt == "docx":
            src_fonts = _docx_fonts(src)
        missing_fonts = _missing_source_fonts(src_fonts) if src_fonts else []
        if missing_fonts:
            notes.append("Fonts requested by the document but not installed (substituted at render time): "
                         + ", ".join(missing_fonts[:10]))
        if rend.blocked:
            notes.append(f"{len(rend.blocked)} external/unsafe resource reference(s) in the HTML were blocked (offline render).")
        xlsx_audit = None
        if fmt == "xlsx" and include_xlsx_audit:
            xlsx_audit = _inspect_xlsx_path(src, workdir)
            for it in xlsx_audit["issues"]:
                issues.append({"code": it["code"], "severity": it["severity"], "sheet": it.get("sheet"),
                               "cell": it.get("cell"), "detail": it["detail"], "fix_hint": it["fix_hint"],
                               "category": "spreadsheet"})
        for i, iss in enumerate(issues, start=1):
            iss.setdefault("severity", ERROR_CODES.get(iss["code"], XLSX_SEVERITY.get(iss["code"], "warning")))
            iss.setdefault("fix_hint", FIX_HINTS.get(iss["code"], XLSX_HINTS.get(iss["code"], "")))
            iss["id"] = f"D{i:03d}"
        crop_info = {"crops": [], "crops_omitted": 0, "vision_token_estimate": None}
        if out_dir is not None and max_crops > 0:
            crop_info = _save_crops(doc, issues, out_dir, _safe_stem(src), digest, max_crops)
        errors = sum(1 for i in issues if i["severity"] == "error")
        warnings = sum(1 for i in issues if i["severity"] == "warning")
        counts: dict[str, int] = {}
        for i in issues:
            counts[i["code"]] = counts.get(i["code"], 0) + 1
        result = {
            "ok": True,
            "tool": "docgate_lint",
            "file": str(src),
            "format": fmt,
            "renderer": {"pptx": "libreoffice", "docx": "libreoffice", "xlsx": "libreoffice", "html": getattr(rend, "renderer", None) or "weasyprint",
                         "pdf": "native"}[fmt],
            "gate_passed": errors == 0,
            "score": max(0, 100 - 15 * errors - 4 * warnings),
            "summary": {"pages": doc.page_count, "errors": errors, "warnings": warnings, "by_code": counts},
            "issues": issues,
            "defect_crops": crop_info["crops"],
            "crops_omitted": crop_info["crops_omitted"],
            "vision_token_estimate": crop_info["vision_token_estimate"],
            "pages": pages,
            "fonts_in_pdf": sorted(fonts),
            "notes": notes,
            "elapsed_sec": _r(time.time() - t0, 2),
        }
        if errors:
            result["hint"] = "Fix the 'error' issues using each fix_hint (inspect defect_crops instead of full-page screenshots), then run docgate_lint again."
        elif warnings:
            result["hint"] = "No errors. Review warnings; they may be intentional design choices."
        else:
            result["hint"] = "No visual defects detected."
        doc.close()
        return result
    finally:
        shutil.rmtree(workdir, ignore_errors=True)


# --------------------------------------------------------------------------- public: render pdf
def render_pdf(file_path: str, output_dir: str | None = None) -> dict:
    src = resolve_input(file_path)
    out_dir = resolve_output_dir(src, output_dir)
    t0 = time.time()
    workdir = Path(tempfile.mkdtemp(prefix="docgate_"))
    try:
        rend = render_to_pdf(src, workdir)
        doc = _open_pdf(rend.pdf)
        stem = _safe_stem(src)
        dst = out_dir / f"{stem}.pdf"
        k = 2
        while dst.exists() and dst.resolve() != src.resolve():
            dst = out_dir / f"{stem}_{k}.pdf"
            k += 1
        if dst.resolve() == src.resolve():
            dst = out_dir / f"{stem}_copy.pdf"
        shutil.copyfile(rend.pdf, dst)
        fonts: set[str] = set()
        unembedded: set[str] = set()
        pages = []
        for pno in range(doc.page_count):
            page = doc[pno]
            for f in page.get_fonts(full=True):
                name = re.sub(r"^[A-Z]{6}\+", "", f[3])
                fonts.add(name)
                if f[1] == "n/a" or not f[1]:
                    pass
            lines = _page_lines(page)
            pr = page.rect
            if lines:
                x0 = min(l["gb"][0] for l in lines); y0 = min(l["gb"][1] for l in lines)
                x1 = max(l["gb"][2] for l in lines); y1 = max(l["gb"][3] for l in lines)
                margins = {"left": _r(x0 - pr.x0), "top": _r(y0 - pr.y0), "right": _r(pr.x1 - x1), "bottom": _r(pr.y1 - y1)}
            else:
                margins = None
            pages.append({"page": pno + 1, "width_pt": _r(pr.width), "height_pt": _r(pr.height),
                          "orientation": "landscape" if pr.width > pr.height else "portrait",
                          "content_margins_pt": margins, "text_chars": sum(len(l["text"].strip()) for l in lines)})
        for pno in range(doc.page_count):
            for f in doc[pno].get_fonts():
                xref = f[0]
                try:
                    if not doc.extract_font(xref)[3] and f[1] not in ("Type3",):
                        unembedded.add(re.sub(r"^[A-Z]{6}\+", "", f[3]))
                except Exception:
                    pass
        res = {"ok": True, "tool": "docgate_render_pdf", "file": str(src), "format": rend.fmt,
               "pdf_path": str(dst), "pdf_bytes": dst.stat().st_size, "page_count": doc.page_count,
               "fonts": sorted(fonts), "fonts_not_embedded": sorted(unembedded), "pages": pages,
               "notes": ([f"{len(rend.blocked)} external/unsafe resource reference(s) in the HTML were blocked."]
                         if rend.blocked else []),
               "elapsed_sec": _r(time.time() - t0, 2),
               "hint": "Run docgate_lint on the same file to check for visual defects before delivery."}
        doc.close()
        return res
    finally:
        shutil.rmtree(workdir, ignore_errors=True)


# --------------------------------------------------------------------------- xlsx audit
XLSX_SEVERITY = {
    "xlsx_err_ref": "error", "xlsx_err_div0": "error", "xlsx_err_value": "error", "xlsx_err_name": "error",
    "xlsx_err_na": "warning", "xlsx_err_num": "error", "xlsx_err_null": "error", "xlsx_circular_ref": "error",
    "xlsx_hash_overflow": "error", "xlsx_text_clipped": "warning", "xlsx_sum_mismatch": "error",
    "xlsx_formula_as_text": "warning", "xlsx_error_propagated": "warning",
}
XLSX_HINTS = {
    "xlsx_err_ref": "Fix the broken cell/sheet reference (#REF!) in the formula.",
    "xlsx_err_div0": "Guard the zero/blank divisor with IF(divisor=0,...) or IFERROR.",
    "xlsx_err_value": "Fix mismatched operand types (text vs number) or function arguments.",
    "xlsx_err_name": "Correct the misspelled function name or undefined named range; quote text arguments.",
    "xlsx_err_na": "Check the lookup key exists, or wrap the lookup with IFNA/IFERROR.",
    "xlsx_err_num": "Fix the numeric domain (e.g. SQRT of a negative number) or spill range.",
    "xlsx_err_null": "Fix the range operator (intersection) in the formula.",
    "xlsx_circular_ref": "Break the circular dependency: the formula refers to itself directly or through other cells.",
    "xlsx_hash_overflow": "Widen the column (or shrink the font / change the number format) so the value is not shown as ###.",
    "xlsx_text_clipped": "Widen the column or enable wrap text; the text is cut off by a neighbouring non-empty cell.",
    "xlsx_sum_mismatch": "Extend the SUM/SUBTOTAL range to include all adjacent numbers, or recalculate the workbook.",
    "xlsx_formula_as_text": "The cell starts with '=' but is stored as text; convert it to a real formula.",
    "xlsx_error_propagated": "This cell shows an error because it references another error cell; fix the source cell first.",
}
_ERR_MAP = {"#REF!": "xlsx_err_ref", "#DIV/0!": "xlsx_err_div0", "#VALUE!": "xlsx_err_value", "#NAME?": "xlsx_err_name",
            "#N/A": "xlsx_err_na", "#NUM!": "xlsx_err_num", "#NULL!": "xlsx_err_null", "#SPILL!": "xlsx_err_num",
            "#CALC!": "xlsx_err_num", "#GETTING_DATA": "xlsx_err_num"}

_CELL_REF = re.compile(r"(?:(?:'(?P<qs>[^']+)'|(?P<s>[A-Za-z0-9_\u0080-\uffff.]+))!)?(?P<c1>\$?[A-Z]{1,3}\$?[0-9]{1,7})(?::(?P<c2>\$?[A-Z]{1,3}\$?[0-9]{1,7}))?")
_STR_LIT = re.compile(r'"(?:[^"]|"")*"')


def _split_ref(ref: str) -> tuple[int, int]:
    from openpyxl.utils.cell import coordinate_to_tuple
    return coordinate_to_tuple(ref.replace("$", ""))


def _formula_refs(formula: str, sheet: str, sheetnames: set[str]) -> tuple[list[tuple[str, int, int]], bool, bool]:
    """Return (cells[(sheet,row,col)], has_ref_error, references_missing_sheet)."""
    f = _STR_LIT.sub('""', formula)
    cells: list[tuple[str, int, int]] = []
    missing = False
    ref_err = "#REF!" in f.upper()
    for m in _CELL_REF.finditer(f):
        # skip function names like LOG10( -> followed by '(' ; and identifiers followed by letters
        end = m.end()
        if end < len(f) and (f[end] == "(" or f[end].isalnum() or f[end] == "_"):
            continue
        start = m.start()
        if start > 0 and (f[start - 1].isalnum() or f[start - 1] in "_."):
            continue
        sh = m.group("qs") or m.group("s") or sheet
        if sh not in sheetnames:
            missing = True
            continue
        try:
            r1, c1 = _split_ref(m.group("c1"))
        except Exception:
            continue
        if m.group("c2"):
            r2, c2 = _split_ref(m.group("c2"))
            if (abs(r2 - r1) + 1) * (abs(c2 - c1) + 1) > 5000:
                # large ranges: record corners only for cycle purposes is insufficient; record all within cap by rows
                rr1, rr2 = sorted((r1, r2)); cc1, cc2 = sorted((c1, c2))
                cnt = 0
                for rr in range(rr1, rr2 + 1):
                    for cc in range(cc1, cc2 + 1):
                        cells.append((sh, rr, cc)); cnt += 1
                        if cnt >= 5000:
                            break
                    if cnt >= 5000:
                        break
                continue
            rr1, rr2 = sorted((r1, r2)); cc1, cc2 = sorted((c1, c2))
            for rr in range(rr1, rr2 + 1):
                for cc in range(cc1, cc2 + 1):
                    cells.append((sh, rr, cc))
        else:
            cells.append((sh, r1, c1))
    return cells, ref_err, missing


def _find_cycles(graph: dict) -> list[list]:
    cycles = []
    color: dict = {}
    stack: list = []
    import sys as _s
    limit = _s.getrecursionlimit()
    _s.setrecursionlimit(max(limit, 10000))

    def dfs(u):
        color[u] = 1
        stack.append(u)
        for v in graph.get(u, ()):
            c = color.get(v, 0)
            if c == 0:
                if v in graph:
                    dfs(v)
            elif c == 1:
                idx = stack.index(v)
                cycles.append(stack[idx:] + [v])
        stack.pop()
        color[u] = 2
    try:
        for u in list(graph):
            if color.get(u, 0) == 0:
                dfs(u)
    except RecursionError:
        pass
    finally:
        _s.setrecursionlimit(limit)
    return cycles


def _col_width_px(ws, col_idx: int) -> float:
    from openpyxl.utils import get_column_letter
    letter = get_column_letter(col_idx)
    dim = ws.column_dimensions.get(letter)
    width = dim.width if dim is not None and dim.width is not None else None
    if width is None:
        fmt = getattr(ws, "sheet_format", None)
        width = getattr(fmt, "defaultColWidth", None) or 8.43
    if dim is not None and getattr(dim, "hidden", False):
        return 0.0
    return math.floor(width * 7 + 5) if width >= 1 else math.floor(width * 12)


def _display_text(value, number_format: str) -> str | None:
    import datetime as _dt
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (_dt.datetime, _dt.date, _dt.time)):
        fmt = (number_format or "").lower()
        if "yyyy" in fmt or "yy" in fmt:
            base = 10
        else:
            base = 8
        if "h" in fmt:
            base += 6
        return "0" * base
    if isinstance(value, (int, float)):
        fmt = number_format or "General"
        v = float(value)
        if "%" in fmt:
            v *= 100
        dec = 0
        m = re.search(r"\.(0+)", fmt)
        if m:
            dec = len(m.group(1))
        elif fmt == "General":
            s = repr(v)
            txt = f"{v:.10g}"
            return txt
        thousands = "," in fmt.split(".")[0]
        txt = f"{abs(v):,.{dec}f}" if thousands else f"{abs(v):.{dec}f}"
        if v < 0:
            txt = "-" + txt
        if "$" in fmt or "₩" in fmt or "\\" in fmt:
            txt = "₩" + txt
        if "%" in fmt:
            txt += "%"
        return txt
    return None


def _text_px(text: str, font_size: float, bold: bool = False) -> float:
    px = 0.0
    for ch in text:
        o = ord(ch)
        if o > 0x2E80:
            px += 2.0
        elif ch in ".,:;'|!i l".replace(" ", " "):
            px += 0.55
        elif ch.isdigit():
            px += 1.0
        elif ch.isupper():
            px += 1.25
        else:
            px += 1.0
    size_factor = (font_size or 11) / 11.0
    return px * 7.0 * size_factor * (1.06 if bold else 1.0) + 5


def _inspect_xlsx_path(src: Path, workdir: Path) -> dict:
    import openpyxl
    check_zip_safety(src)
    try:
        wb_f = openpyxl.load_workbook(src, data_only=False)
        wb_c = openpyxl.load_workbook(src, data_only=True)
    except Exception:
        raise DocGateError("invalid_file", "The workbook could not be read by openpyxl.",
                           "Check that the file is a valid .xlsx workbook and not password-protected.")
    notes: list[str] = []
    recalc_vals: dict[tuple[str, str], Any] = {}
    recalc_ok = False
    try:
        rc = _lo_convert(src, workdir / "recalc", "xlsx", workdir)
        wb_r = openpyxl.load_workbook(rc, data_only=True)
        for ws in wb_r.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    if c.value is not None:
                        recalc_vals[(ws.title, c.coordinate)] = c.value
        recalc_ok = True
    except DocGateError as e:
        if e.code == "libreoffice_missing":
            notes.append("LibreOffice not found: formulas were not recalculated; cached values and static checks only.")
        else:
            notes.append(f"LibreOffice recalculation failed ({e.code}); cached values only.")
    except Exception:
        notes.append("LibreOffice recalculation failed; cached values only.")

    # PDF render to detect ### and LO error codes (Err:522 circular)
    pdf_tokens: dict[str, int] = {}
    try:
        pdf = _lo_convert(src, workdir / "xlpdf", "pdf", workdir)
        d = pymupdf.open(pdf)
        for p in d:
            for w in p.get_text("words"):
                t = w[4].strip()
                if t == "###" or re.fullmatch(r"Err:\d{3}", t):
                    pdf_tokens[t] = pdf_tokens.get(t, 0) + 1
        d.close()
    except Exception:
        pass

    issues: list[dict] = []
    sheetnames = set(wb_f.sheetnames)
    graph: dict = {}
    formula_cells: dict = {}
    total_cells = 0
    err_cells: set = set()

    def add(code, sheet, cell, detail, **extra):
        it = {"code": code, "severity": XLSX_SEVERITY.get(code, "warning"), "sheet": sheet, "cell": cell,
              "detail": detail, "fix_hint": XLSX_HINTS.get(code, "")}
        it.update(extra)
        issues.append(it)

    for ws in wb_f.worksheets:
        wsc = wb_c[ws.title]
        for row in ws.iter_rows():
            for c in row:
                if c.value is None:
                    continue
                total_cells += 1
                if total_cells > MAX_CELLS:
                    break
                v = c.value
                is_formula = isinstance(v, str) and v.startswith("=") and c.data_type == "f"
                if hasattr(v, "text"):  # ArrayFormula
                    is_formula = True
                    v = v.text
                cached = wsc[c.coordinate].value
                recalc = recalc_vals.get((ws.title, c.coordinate))
                if not is_formula:
                    if isinstance(v, str) and v.strip().upper() in _ERR_MAP:
                        code = _ERR_MAP[v.strip().upper()]
                        add(code, ws.title, c.coordinate, f"Cell contains the error value {v.strip()}.", value=v.strip())
                        err_cells.add((ws.title, c.coordinate))
                    elif isinstance(v, str) and v.startswith("=") and c.data_type == "s":
                        add("xlsx_formula_as_text", ws.title, c.coordinate, "Cell starts with '=' but is stored as text.",
                            value=v[:80])
                    continue
                formula = str(v)
                formula_cells[(ws.title, c.coordinate)] = formula
                refs, ref_err, missing = _formula_refs(formula, ws.title, sheetnames)
                graph[(ws.title, c.row, c.column)] = [r for r in refs]
                shown = None
                for cand in (recalc, cached):
                    if isinstance(cand, str) and cand.strip().upper() in _ERR_MAP:
                        shown = cand.strip().upper()
                        break
                if ref_err or missing:
                    add("xlsx_err_ref", ws.title, c.coordinate,
                        "Formula contains #REF! or references a sheet that does not exist." ,
                        formula=formula[:120], value=shown)
                    err_cells.add((ws.title, c.coordinate))
                    continue
                if shown:
                    add(_ERR_MAP[shown], ws.title, c.coordinate, f"Formula evaluates to {shown}.",
                        formula=formula[:120], value=shown)
                    err_cells.add((ws.title, c.coordinate))
        if total_cells > MAX_CELLS:
            notes.append(f"Cell scan stopped at {MAX_CELLS} non-empty cells.")
            break

    # circular references
    cycles = _find_cycles(graph)
    circ_cells = set()
    for cyc in cycles:
        for node in cyc[:-1]:
            circ_cells.add(node)
    for node in sorted(circ_cells):
        cyc = next(c for c in cycles if node in c[:-1])
        # replace earlier error entries for this cell (LO reports circular as #VALUE!)
        ncoord = openpyxl_coord(node[1], node[2])
        issues[:] = [i for i in issues if not (i.get("sheet") == node[0] and i.get("cell") == ncoord
                                               and i["code"] in ("xlsx_err_value", "xlsx_err_ref", "xlsx_error_propagated"))]
        add("xlsx_circular_ref", node[0], ncoord, "Circular reference: " + " -> ".join(f"{s}!{openpyxl_coord(r, c)}" for s, r, c in cyc),
            formula=formula_cells.get(node, "")[:120])
    if pdf_tokens.get("Err:522") and not circ_cells:
        notes.append(f"Rendered sheet shows {pdf_tokens['Err:522']} 'Err:522' (circular reference) marker(s).")

    # mark propagated errors as warnings (cell shows error only because a precedent is an error)
    err_nodes = set()
    for i in issues:
        if i["code"].startswith("xlsx_err") or i["code"] == "xlsx_circular_ref":
            err_nodes.add((i["sheet"], i["cell"]))
    for i in issues:
        key = (i.get("sheet"), i.get("cell"))
        if i["code"] in ("xlsx_err_value", "xlsx_err_div0", "xlsx_err_na", "xlsx_err_ref") and key in formula_cells:
            from openpyxl.utils.cell import coordinate_to_tuple
            rr, cc = coordinate_to_tuple(key[1])
            refs = graph.get((key[0], rr, cc), [])
            bad_pre = [r for r in refs if (r[0], openpyxl_coord(r[1], r[2])) in err_nodes and (r[0], openpyxl_coord(r[1], r[2])) != key]
            f = formula_cells[key].upper()
            direct = ("/" in f and i["code"] == "xlsx_err_div0")
            if bad_pre and not direct and "#REF!" not in f:
                i["code"] = "xlsx_error_propagated"
                i["severity"] = "warning"
                i["caused_by"] = [f"{s}!{openpyxl_coord(r, c)}" for s, r, c in bad_pre[:5]]
                i["detail"] = "Cell shows an error propagated from " + ", ".join(i["caused_by"]) + "."
                i["fix_hint"] = XLSX_HINTS["xlsx_error_propagated"]

    # column width overflow (###) and clipped text
    hash_cells = []
    for ws in wb_f.worksheets:
        wsc = wb_c[ws.title]
        merged_starts = {}
        for mr in ws.merged_cells.ranges:
            merged_starts[(mr.min_row, mr.min_col)] = mr
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if v is None:
                    continue
                if (c.row, c.column) in {(mr.min_row, mr.min_col) for mr in ws.merged_cells.ranges}:
                    continue
                val = recalc_vals.get((ws.title, c.coordinate), wsc[c.coordinate].value)
                if isinstance(v, str) and v.startswith("="):
                    if val is None:
                        val = wsc[c.coordinate].value
                else:
                    val = v
                width_px = _col_width_px(ws, c.column)
                if width_px <= 0:
                    continue
                size = c.font.sz or 11
                bold = bool(c.font.b)
                disp = _display_text(val, c.number_format)
                if disp is not None:
                    need = _text_px(disp, size, bold)
                    if isinstance(val, (int, float)) or hasattr(val, "year"):
                        if need > width_px + 1:
                            hash_cells.append((ws.title, c.coordinate))
                            add("xlsx_hash_overflow", ws.title, c.coordinate,
                                f"Column is too narrow for the displayed value ({disp}); Excel shows ###.",
                                column_width_px=_r(width_px), needed_px=_r(need))
                elif isinstance(val, str) and val.strip() and not val.startswith("="):
                    nxt = ws.cell(row=c.row, column=c.column + 1).value
                    align = c.alignment.horizontal
                    if nxt is not None and not c.alignment.wrap_text and align not in ("right", "center"):
                        need = _text_px(val, size, bold)
                        if need > width_px * 1.02 + 2 and len(val) > 3:
                            add("xlsx_text_clipped", ws.title, c.coordinate,
                                "Text is wider than the column and the neighbouring cell is not empty, so it is cut off.",
                                column_width_px=_r(width_px), needed_px=_r(need))
    if pdf_tokens.get("###") and not hash_cells:
        notes.append(f"Rendered sheet shows {pdf_tokens['###']} '###' marker(s) but no narrow numeric column was matched.")

    # SUM range mismatch: SUM over a column range that excludes adjacent numeric cells directly above/below
    for (sheet, coord), formula in formula_cells.items():
        m = re.fullmatch(r"=\s*(SUM|SUBTOTAL)\(\s*(?:(?:10[1-9]|[1-9])\s*,\s*)?(\$?[A-Z]{1,3}\$?\d{1,7})\s*:\s*(\$?[A-Z]{1,3}\$?\d{1,7})\s*\)\s*",
                         formula, re.I)
        if not m:
            continue
        ws = wb_f[sheet]
        wsc = wb_c[sheet]
        try:
            r1, c1 = _split_ref(m.group(2)); r2, c2 = _split_ref(m.group(3))
        except Exception:
            continue
        if c1 != c2:
            continue
        top, bot = sorted((r1, r2))

        def num_at(r):
            if r < 1:
                return None
            cc = ws.cell(row=r, column=c1)
            val = recalc_vals.get((sheet, cc.coordinate), wsc[cc.coordinate].value)
            if isinstance(cc.value, str) and cc.value.startswith("=") and val is None:
                return None
            return val if isinstance(val, (int, float)) and not isinstance(val, bool) else None
        missed = []
        r = bot + 1
        while r < bot + 200 and num_at(r) is not None:
            # stop if the row looks like a totals row (label contains total/합계)
            label = ws.cell(row=r, column=max(1, c1 - 1)).value
            if isinstance(label, str) and re.search(r"total|합계|sum|소계|총", label, re.I):
                break
            if isinstance(ws.cell(row=r, column=c1).value, str) and str(ws.cell(row=r, column=c1).value).upper().startswith(("=SUM", "=SUBTOTAL")):
                break
            missed.append(r); r += 1
        r = top - 1
        while r >= 1 and top - r < 200 and num_at(r) is not None:
            missed.append(r); r -= 1
        if missed:
            add("xlsx_sum_mismatch", sheet, coord,
                "SUM range " + m.group(2) + ":" + m.group(3) + " excludes adjacent numeric cell(s) in the same column: "
                + ", ".join(openpyxl_coord(x, c1) for x in sorted(missed)[:10]), formula=formula[:120])

    errors = sum(1 for i in issues if i["severity"] == "error")
    warnings = sum(1 for i in issues if i["severity"] == "warning")
    by_code: dict[str, int] = {}
    for i in issues:
        by_code[i["code"]] = by_code.get(i["code"], 0) + 1
    return {"sheets": wb_f.sheetnames, "cells_scanned": total_cells, "recalculated_with_libreoffice": recalc_ok,
            "issues": issues, "errors": errors, "warnings": warnings, "by_code": by_code, "notes": notes,
            "pdf_markers": pdf_tokens}


def openpyxl_coord(row: int, col: int) -> str:
    from openpyxl.utils import get_column_letter
    return f"{get_column_letter(col)}{row}"


def inspect_xlsx(file_path: str) -> dict:
    src = resolve_input(file_path)
    if src.suffix.lower() != ".xlsx":
        raise DocGateError("unsupported_format", "docgate_inspect_xlsx only accepts .xlsx files.",
                           "For visual/layout checks of PPTX, DOCX, PDF or HTML use docgate_lint.")
    t0 = time.time()
    workdir = Path(tempfile.mkdtemp(prefix="docgate_"))
    try:
        a = _inspect_xlsx_path(src, workdir)
    finally:
        shutil.rmtree(workdir, ignore_errors=True)
    return {"ok": True, "tool": "docgate_inspect_xlsx", "file": str(src), "gate_passed": a["errors"] == 0,
            "summary": {"sheets": a["sheets"], "cells_scanned": a["cells_scanned"], "errors": a["errors"],
                        "warnings": a["warnings"], "by_code": a["by_code"],
                        "recalculated_with_libreoffice": a["recalculated_with_libreoffice"]},
            "issues": a["issues"], "notes": a["notes"], "elapsed_sec": _r(time.time() - t0, 2),
            "hint": ("Fix error cells at the listed sheet!cell coordinates using fix_hint, then re-run."
                     if a["errors"] else "No spreadsheet errors detected.")}
