#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Universal Drag-and-Drop & Clipboard URI/Filename Resolver for Antigravity File Studio.

Resolves dropped items coming from:
1. Antigravity Chat Canvas `[filename](file:///...)` link pills (`text/uri-list`, `text/html`, `text/plain`)
2. Antigravity / VSCode File Explorer & Diff lists (`ResourceURLs`, `codefiles`, `text/uri-list`)
3. Bare filenames or relative paths (resolved via smart project & recent-folder search)
4. Direct OS Explorer dropped `File` blobs (staged in `${PLUGIN_DATA}/dropped_files/`)
"""

from __future__ import annotations

import base64
from collections import deque
import html as html_lib
import json
import os
import re
import shutil
import urllib.parse
from html.parser import HTMLParser
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional

MD_LINK_RE = re.compile(r"""\[[^\]]*\]\((file://[^)\s]+)\)""", re.IGNORECASE)
FILE_URI_RE = re.compile(r"""file:///[^\s"'<>)\]]+""", re.IGNORECASE)
WIN_PATH_RE = re.compile(r"""[A-Za-z]:[\\/][^\r\n"'<>|?*]+""")

SKIP_SEARCH_DIRS = {
    ".git",
    ".hg",
    ".svn",
    "node_modules",
    "__pycache__",
    ".venv",
    "venv",
    "env",
    "$RECYCLE.BIN",
    "System Volume Information",
    "backups",
    "ppt_cache",
    "legacy_conv_cache",
}


def try_parse_single_path(raw: str) -> Optional[Path]:
    s = (raw or "").strip().strip("\"'\x60<> ")
    if not s or "\0" in s:
        return None
    try:
        if s.lower().startswith("file:"):
            uri = urllib.parse.urlsplit(s)
            path = urllib.parse.unquote(uri.path)
            if uri.netloc and uri.netloc.lower() != "localhost":
                host = urllib.parse.unquote(uri.netloc)
                path = (host if re.fullmatch(r"[A-Za-z]:", host) else "//" + host) + path
            # A literal "%20" in a filename takes precedence over legacy double encoding.
            candidates = [path, urllib.parse.unquote(path)]
        else:
            candidates = [s, re.sub(r"#L\d+(?:-L?\d+)?$", "", s, flags=re.I)]
        for path in dict.fromkeys(candidates):
            if os.name == "nt" and re.match(r"^/[A-Za-z]:[/\\]", path):
                path = path[1:]
            p = Path(path).expanduser()
            if p.is_absolute() and p.is_file():
                return p.resolve()
    except (OSError, RuntimeError, ValueError):
        return None
    return None


class _LinkParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.candidates = []
        self.label = None

    def handle_starttag(self, tag, attrs):
        if tag == "a":
            href = dict(attrs).get("href")
            if href:
                self.candidates.append(href)
            self.label = []

    def handle_data(self, data):
        if self.label is not None:
            self.label.append(data)

    def handle_endtag(self, tag):
        if tag == "a" and self.label is not None:
            self.candidates.append("".join(self.label).strip())
            self.label = None


def extract_candidate_strings(drop_data: Dict[str, Any]) -> List[str]:
    candidates: List[str] = []
    raw_map: Dict[str, str] = drop_data.get("mimeData") or {}

    # Priority order of MIME payloads
    ordered_values: List[str] = []
    for key in ("ResourceURLs", "codefiles", "text/uri-list", "text/html", "text/plain"):
        if key in raw_map and raw_map[key]:
            ordered_values.append(str(raw_map[key]))
    for k, v in raw_map.items():
        if v and str(v) not in ordered_values:
            ordered_values.append(str(v))

    for blob in ordered_values:
        text = blob.strip()
        if not text:
            continue
        # JSON array check (e.g. `["file:///..."]` from ResourceURLs / codefiles)
        if text.startswith("["):
            try:
                arr = json.loads(text)
                if isinstance(arr, list):
                    for item in arr:
                        if isinstance(item, str):
                            candidates.append(item)
                        elif isinstance(item, dict):
                            uri = item.get("uri", item)
                            if isinstance(uri, dict) and uri.get("scheme") == "file" and isinstance(uri.get("path"), str):
                                candidates.append(urllib.parse.urlunsplit(("file", uri.get("authority") or "", uri["path"], "", "")))
                            for dk in ("uri", "path", "fsPath", "external"):
                                if isinstance(item.get(dk), str):
                                    candidates.append(item[dk])
            except Exception:
                pass

        if re.search(r"<a\b", text, re.I):
            parser = _LinkParser()
            try:
                parser.feed(text)
                parser.close()
            except (ValueError, AssertionError):
                pass
            candidates.extend(parser.candidates)
        # Markdown [label](file://...) extraction
        for m in MD_LINK_RE.finditer(text):
            candidates.append(m.group(1))
        # Complete URI-list entries may contain parentheses or unescaped spaces.
        candidates.extend(line.strip() for line in text.splitlines() if line.lower().startswith("file:"))
        # Embedded file:///... substring extraction
        for m in FILE_URI_RE.finditer(text):
            candidates.append(m.group(0))
        # Embedded Windows path D:\... extraction
        for m in WIN_PATH_RE.finditer(text):
            candidates.append(m.group(0))
        # Line-by-line uri-list / plain text
        for line in text.splitlines():
            ln = line.strip()
            if ln and not ln.startswith("#"):
                candidates.append(ln)

    if drop_data.get("filePath"):
        candidates.insert(0, str(drop_data["filePath"]))
    if drop_data.get("fileName"):
        candidates.append(str(drop_data["fileName"]))
    return list(dict.fromkeys(candidates))


def search_filename_in_roots(
    target_name: str,
    search_roots: Iterable[Path],
    expected_size: Optional[int] = None,
) -> Optional[Path]:
    """Fast bounded BFS search for bare filename or relative subpath across project folders."""
    clean_name = html_lib.unescape(target_name).strip().strip("\"'` ")
    # Strip leading emoji/icon badges if copied from UI pill text (e.g. "📄 foo.docx" -> "foo.docx")
    clean_name = re.sub(r"^[📄📘📗📙📑📂]\ufe0f?\s+", "", clean_name).strip()
    if not clean_name or "." not in Path(clean_name).name:
        return None

    target_base = Path(clean_name).name.lower()
    best_match: Optional[Path] = None
    best_mtime = -1.0

    seen_dirs: set[str] = set()
    queue = deque()

    for r in search_roots:
        try:
            rp = r.resolve()
            if rp.is_dir() and str(rp) not in seen_dirs:
                # Direct relative check first!
                direct = (rp / clean_name)
                if direct.is_file() and (expected_size is None or direct.stat().st_size == expected_size):
                    return direct.resolve()
                seen_dirs.add(str(rp))
                queue.append((rp, 0))
        except Exception:
            continue

    visited = 0
    while queue and visited < 2600:
        cur, depth = queue.popleft()
        visited += 1
        try:
            with os.scandir(cur) as it:
                for entry in it:
                    ename = entry.name
                    if ename.startswith("~$"):
                        continue
                    if entry.is_file(follow_symlinks=False):
                        if ename.lower() == target_base:
                            st = entry.stat()
                            if expected_size is not None:
                                if st.st_size == expected_size:
                                    return Path(entry.path).resolve()
                                continue
                            if st.st_mtime > best_mtime:
                                best_mtime = st.st_mtime
                                best_match = Path(entry.path).resolve()
                    elif entry.is_dir(follow_symlinks=False):
                        if depth < 6 and not ename.startswith(".") and ename not in SKIP_SEARCH_DIRS:
                            ep = str(Path(entry.path).resolve())
                            if ep not in seen_dirs:
                                seen_dirs.add(ep)
                                queue.append((Path(entry.path), depth + 1))
        except OSError:
            continue

    return best_match


def _add_ancestors(roots: List[Path], file_or_dir: Path, max_up: int = 4) -> None:
    cur = file_or_dir if file_or_dir.is_dir() else file_or_dir.parent
    steps = 0
    while cur.is_dir() and steps < max_up:
        if cur.parent == cur:
            break
        roots.append(cur)
        cur = cur.parent
        steps += 1


def resolve_dropped_item(
    drop_data: Dict[str, Any],
    active_file: Optional[str],
    recent_files: List[Dict[str, Any]],
    known_workspaces: Optional[List[str]] = None,
) -> Optional[Path]:
    candidates = extract_candidate_strings(drop_data)

    # Pass 1: Direct file:// URI or full path resolution
    for cand in candidates:
        resolved = try_parse_single_path(cand)
        if resolved is not None:
            return resolved

    # Pass 2: Build prioritized search roots (active file ancestors -> known workspaces -> recents ancestors -> cwd -> home -> drives)
    roots: List[Path] = []
    if active_file:
        _add_ancestors(roots, Path(active_file), max_up=4)

    for ws in (known_workspaces or []):
        if ws and Path(ws).is_dir():
            roots.append(Path(ws))

    for rec in recent_files[:15]:
        rp = rec.get("path")
        if rp:
            _add_ancestors(roots, Path(rp), max_up=4)

    roots.append(Path(os.getcwd()))
    home = Path.home()
    for sub in ("Desktop", "Downloads", "Documents"):
        if (home / sub).is_dir():
            roots.append(home / sub)

    if os.name == "nt":
        for drv in ("F:\\", "D:\\", "E:\\", "C:\\"):
            if os.path.isdir(drv):
                roots.append(Path(drv))

    expected_size = drop_data.get("fileSize")
    exp_sz_int = (expected_size if drop_data.get("fileName") and isinstance(expected_size, int)
                  and expected_size >= 0 else None)

    checked_names = set()
    for cand in candidates:
        # Also extract inner text if HTML `<a ...>filename.docx</a>`
        plain_cand = re.sub(r"<[^>]+>", " ", cand).strip()
        for probe in (cand, plain_cand):
            if (not probe or len(probe) > 1024 or re.search(r"[<>|\r\n]", probe)
                    or "://" in probe or Path(probe).is_absolute() or probe in checked_names):
                continue
            checked_names.add(probe)
            hit = search_filename_in_roots(probe, roots, expected_size=exp_sz_int)
            if hit is not None:
                return hit

    return None


def stage_dropped_blob_chunk(
    staging_dir: Path,
    upload_id: str,
    file_name: str,
    chunk_index: int,
    total_chunks: int,
    chunk_base64: str,
) -> Dict[str, Any]:
    from studio_state import file_lock

    if not re.fullmatch(r"[A-Za-z0-9_-]{1,64}", upload_id) or not 0 <= chunk_index < total_chunks:
        raise ValueError("无效的上传编号或分块序号")
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", Path(file_name).name).rstrip(". ")
    if not name or Path(name).is_reserved():
        raise ValueError("无效的上传文件名")
    # Each transfer owns its final path, even when two source folders share a basename.
    folder = staging_dir / ("upload_" + upload_id)
    chunks = folder / ".parts"
    final_path = folder / name
    if name.lower() in {".parts", ".upload.lock"}:
        raise ValueError("无效的上传文件名")
    with file_lock(folder / ".upload.lock"):
        if final_path.is_file():
            return {"done": True, "filePath": str(final_path.resolve())}
        chunks.mkdir(exist_ok=True)
        (chunks / str(chunk_index)).write_bytes(base64.b64decode(chunk_base64, validate=True))
        if chunk_index == total_chunks - 1:
            # Retrying a chunk replaces its part. A missing part cannot publish a partial preview.
            assembled = chunks / "assembled"
            with assembled.open("wb") as dst:
                for index in range(total_chunks):
                    with (chunks / str(index)).open("rb") as src:
                        shutil.copyfileobj(src, dst)
            os.replace(assembled, final_path)
            for index in range(total_chunks):
                (chunks / str(index)).unlink()
            chunks.rmdir()
            return {"done": True, "filePath": str(final_path.resolve())}
    return {"done": False, "chunkIndex": chunk_index}



def read_os_clipboard_payload() -> Dict[str, Any]:
    """
    Read file drops (`CF_HDROP`), rich HTML links (`HTML Format` containing `<a href="file://...">`
    copied from Antigravity Chat Canvas!), and plain text paths/URIs directly from the OS clipboard.
    """
    mime_data: Dict[str, str] = {}
    first_file_path = ""

    if os.name == "nt":
        try:
            import win32clipboard
            import win32con

            html_fmt = win32clipboard.RegisterClipboardFormat("HTML Format")
            fnw_fmt = win32clipboard.RegisterClipboardFormat("FileNameW")
            win32clipboard.OpenClipboard()
            try:
                if win32clipboard.IsClipboardFormatAvailable(win32con.CF_HDROP):
                    files = win32clipboard.GetClipboardData(win32con.CF_HDROP)
                    if files:
                        first_file_path = str(files[0]).rstrip("\x00")
                elif win32clipboard.IsClipboardFormatAvailable(fnw_fmt):
                    raw_fnw = win32clipboard.GetClipboardData(fnw_fmt)
                    if isinstance(raw_fnw, bytes):
                        first_file_path = raw_fnw.decode("utf-16le", errors="ignore").split("\x00", 1)[0]
                    elif isinstance(raw_fnw, str):
                        first_file_path = raw_fnw.split("\x00", 1)[0]
                if win32clipboard.IsClipboardFormatAvailable(html_fmt):
                    raw_html = win32clipboard.GetClipboardData(html_fmt)
                    if isinstance(raw_html, bytes):
                        mime_data["text/html"] = raw_html.decode("utf-8", errors="replace").rstrip("\x00")
                    elif isinstance(raw_html, str):
                        mime_data["text/html"] = raw_html.rstrip("\x00")
                if win32clipboard.IsClipboardFormatAvailable(win32con.CF_UNICODETEXT):
                    txt = win32clipboard.GetClipboardData(win32con.CF_UNICODETEXT)
                    if txt:
                        mime_data["text/plain"] = str(txt).rstrip("\x00")
            finally:
                win32clipboard.CloseClipboard()
        except Exception:
            pass
    elif os.uname().sysname == "Darwin":
        import subprocess

        try:
            out = subprocess.check_output(["pbpaste"], text=True, timeout=2)
            if out.strip():
                mime_data["text/plain"] = out.strip()
        except Exception:
            pass

    return {"mimeData": mime_data, "filePath": first_file_path}


_CLIP_CACHE_SIG = None
_CLIP_CACHE_RESULT: Optional[str] = None


def peek_clipboard_file_fast(
    active_file: Optional[str],
    recent_files: List[Dict[str, Any]],
    known_workspaces: Optional[List[str]] = None,
) -> Optional[Dict[str, str]]:
    """
    Zero-overhead cached clipboard file detector: only resolves once per unique clipboard change,
    returning `{"path": ..., "name": ...}` if the user just copied a file/link/filename!
    """
    global _CLIP_CACHE_SIG, _CLIP_CACHE_RESULT
    clip = read_os_clipboard_payload()
    fp = clip.get("filePath") or ""
    md = clip.get("mimeData") or {}
    plain = (md.get("text/plain") or "").strip()
    html_s = (md.get("text/html") or "").strip()

    # Ignore huge multi-line prose paragraphs copied during normal writing!
    if not fp and "file://" not in html_s.lower() and "file://" not in plain.lower():
        if not plain or len(plain) > 320 or "\n" in plain.strip():
            return None
        # Must end with a plausible file extension (.docx, .pdf, .pptx, .xlsx, .dta, etc.)
        if not re.search(r"\.[A-Za-z0-9]{2,8}[\"'`\s]*$", plain):
            return None

    sig = (fp, plain, html_s, active_file, tuple(known_workspaces or ()),
           tuple(r.get("path") for r in recent_files[:15]))
    if sig != _CLIP_CACHE_SIG:
        _CLIP_CACHE_SIG = sig
        resolved = resolve_dropped_item(clip, active_file, recent_files, known_workspaces)
        _CLIP_CACHE_RESULT = str(resolved) if (resolved and resolved.is_file()) else None

    if _CLIP_CACHE_RESULT and Path(_CLIP_CACHE_RESULT).is_file():
        p = Path(_CLIP_CACHE_RESULT)
        return {"path": str(p), "name": p.name}
    return None
