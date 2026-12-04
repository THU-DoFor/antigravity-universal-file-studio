#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Office Local Studio MCP Server for Antigravity (SEP-1865 MCP Apps + Antigravity Extensions)

Unified local Office preview & lossless quick-edit workbench supporting:
1. Word (.docx, .doc, .rtf, .odt):
   - 1:1 A4 paginated simulation (`docx-preview`), chapter outline, lossless Run Surgery,
     academic + MS Word dual word count HUD, `【待填】` batch fill, Undo & PDF export.
2. Excel & Spreadsheets (.xlsx, .xlsm, .xls, .csv, .tsv):
   - Multi-sheet tabs, merged cells, formulas (`fx`) + evaluated values, selection stats
     (Sum/Avg/Count/Min/Max), instant search filter, double-click lossless cell write-back, Undo & PDF export.
3. PowerPoint Presentations (.pptx, .ppt, .odp):
   - Pixel-perfect Retina slide rendering (LibreOffice Impress + PyMuPDF), slide filmstrip thumbnails,
     speaker notes, lossless `.pptx` DrawingML `<a:t>` text editing, Undo & PDF export.
4. Native Windows 11 File Explorer integration:
   - One-click native `GetOpenFileNameW` Explorer file picker & `explorer.exe /select` file reveal.
"""

from __future__ import annotations

import argparse
import base64
import copy
import datetime as dt
import hashlib
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import traceback
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from lxml import etree

# Ensure sibling helper modules import cleanly
SERVER_DIR = Path(__file__).resolve().parent
if str(SERVER_DIR) not in sys.path:
    sys.path.insert(0, str(SERVER_DIR))

from conversation_radar import scan_conversation_radar
from drop_resolver import (
    peek_clipboard_file_fast,
    read_os_clipboard_payload,
    resolve_dropped_item,
    stage_dropped_blob_chunk,
)
from excel_engine import analyze_excel_or_csv, edit_spreadsheet_cells
from floating_drop_capsule import get_capsule_running_info, launch_or_toggle_capsule
from ppt_engine import (
    analyze_presentation,
    edit_pptx_nodes,
    ensure_rendered_slides_cache,
    find_soffice_cli,
    read_hd_slide_png_base64,
)
from universal_engine import (
    ARCHIVE_EXTS,
    DATA_GRID_EXTS,
    EBOOK_FITZ_EXTS,
    EMAIL_EXTS,
    FONT_EXTS,
    IMAGE_EXTS,
    NOTEBOOK_EXTS,
    TEXT_CODE_EXTS,
    VISIO_EXTS,
    WPS_EXCEL_EXTS,
    WPS_PPT_EXTS,
    WPS_WORD_EXTS,
    analyze_ebook_or_visio,
    analyze_image_file,
    analyze_inspector_file,
    analyze_scientific_data,
    convert_image_format,
    ensure_ebook_or_visio_cache,
    export_scientific_data_to_xlsx,
    extract_archive_beside,
)
from studio_state import default_data_dir, external_sequence, read_state, record_file_open, state_transaction
from win_file_dialog import pick_office_file_native, reveal_in_windows_explorer

if hasattr(sys.stdin, "reconfigure"):
    sys.stdin.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", newline="\n")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

APP_URI = "ui://word-studio/app-v311.html"
RESOURCE_MIME_TYPE = "text/html;profile=mcp-app"
CHUNK_RAW_BYTES = 900 * 1024
MAX_UNDO_PER_FILE = 20

WORD_EXTS = {".docx", ".doc", ".rtf", ".odt"} | WPS_WORD_EXTS
EXCEL_EXTS = {".xlsx", ".xlsm", ".xls", ".csv", ".tsv"} | WPS_EXCEL_EXTS | DATA_GRID_EXTS
PPT_EXTS = {".pptx", ".ppt", ".odp"} | WPS_PPT_EXTS | EBOOK_FITZ_EXTS | VISIO_EXTS
INSPECTOR_EXTS = ARCHIVE_EXTS | NOTEBOOK_EXTS | EMAIL_EXTS | FONT_EXTS | TEXT_CODE_EXTS
OFFICE_EXTS = WORD_EXTS | EXCEL_EXTS | PPT_EXTS | IMAGE_EXTS | INSPECTOR_EXTS
# Workspace auto-scan focuses on non-trivial Office/Data/Image/Archive formats (skipping raw .png/.jpg & source code clutter unless opened)
DISCOVER_SKIP_COMMON_IMG = {".png", ".jpg", ".jpeg", ".gif", ".svg"} | TEXT_CODE_EXTS
PRIMARY_DOC_EXTS = WORD_EXTS | {".pdf", ".pptx", ".ppt", ".odp", ".dps", ".vsdx", ".vsd", ".xlsx", ".xlsm", ".xls", ".et", ".ods", ".csv", ".dta", ".sav", ".epub"}

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
XML_NS = "http://www.w3.org/XML/1998/namespace"


def w_tag(local: str) -> str:
    return f"{{{W_NS}}}{local}"


def classify_office_ext(file_path: str | Path) -> str:
    name_low = Path(file_path).name.lower()
    if name_low.endswith((".tar.gz", ".tar.bz2", ".tar.xz")):
        return "inspector"
    ext = Path(file_path).suffix.lower()
    if ext in WORD_EXTS:
        return "word"
    if ext in EXCEL_EXTS:
        return "excel"
    if ext in PPT_EXTS:
        return "ppt"
    if ext in IMAGE_EXTS:
        return "image"
    if ext in INSPECTOR_EXTS:
        return "inspector"
    return "word"


def log_err(msg: str) -> None:
    ts = dt.datetime.now().strftime("%H:%M:%S")
    sys.stderr.write(f"[office-studio {ts}] {msg}\n")
    sys.stderr.flush()


def existing_file(path: Any) -> Optional[str]:
    try:
        return path if isinstance(path, str) and path and Path(path).is_file() else None
    except (OSError, ValueError):
        return None


def atomic_replace_file(src_tmp: Path, target: Path, keep_source: bool = False) -> None:
    """Safely write back to target Office file on Windows, retrying briefly for AV scanners."""
    last_exc: Optional[Exception] = None
    for attempt in range(5):
        try:
            if keep_source:
                shutil.copy2(src_tmp, target)
            else:
                os.replace(src_tmp, target)
            return
        except PermissionError as exc:
            last_exc = exc
            time.sleep(0.06 * (attempt + 1))
    raise RuntimeError(
        f"无法写入文件「{target.name}」：该文档可能正在 Office / WPS 或其他程序中打开被锁定，请先关闭外部占用后再保存。"
    ) from last_exc


# ============================================================================
# Persistent State, Render Cache & Multi-Format Undo Manager
# ============================================================================


class StateManager:
    def __init__(self, data_dir: Path, plugin_root: Path):
        self.data_dir = data_dir
        self.plugin_root = plugin_root
        self.data_dir.mkdir(parents=True, exist_ok=True)
        self.backups_dir = self.data_dir / "backups"
        self.backups_dir.mkdir(parents=True, exist_ok=True)
        self.ppt_cache_dir = self.data_dir / "ppt_cache"
        self.ppt_cache_dir.mkdir(parents=True, exist_ok=True)
        self.legacy_cache_dir = self.data_dir / "legacy_conv_cache"
        self.legacy_cache_dir.mkdir(parents=True, exist_ok=True)
        self.dropped_dir = self.data_dir / "dropped_files"
        self.dropped_dir.mkdir(parents=True, exist_ok=True)
        self.preview_cache: Dict[Tuple[str, int, int], bytes] = {}
        self.reload_from_disk()

    def reload_from_disk(self) -> None:
        self._state = read_state(self.data_dir)

    @staticmethod
    def norm_path(p: str | Path) -> str:
        return str(Path(p).expanduser().resolve())

    def record_open(self, file_path: str, is_external: bool = False) -> str:
        self._state = record_file_open(
            self.data_dir, file_path, is_external=is_external, doc_kind=classify_office_ext(file_path)
        )
        return self._state["activeFile"]

    def get_external_sync_info(self) -> Dict[str, Any]:
        self.reload_from_disk()
        snapshot = self._state
        active = existing_file(snapshot.get("activeFile"))
        seq = external_sequence(snapshot)
        return {
            "activeFile": active,
            "externalOpenFile": existing_file(snapshot.get("externalOpenFile")),
            "externalSeq": seq,
            "externalTriggerSeq": seq,
            "clipboardFile": peek_clipboard_file_fast(
                active_file=active, recent_files=snapshot.get("recentFiles") or [],
                known_workspaces=snapshot.get("knownWorkspaces") or [],
            ),
            "capsule": get_capsule_running_info(self.data_dir),
        }

    def get_active_file(self) -> Optional[str]:
        self.reload_from_disk()
        af = existing_file(self._state.get("activeFile"))
        if af:
            return af
        for r in self._state.get("recentFiles", []):
            rp = existing_file(r.get("path")) if isinstance(r, dict) else None
            if rp:
                return rp
        return None

    def get_recent_files(self) -> List[Dict[str, Any]]:
        out = []
        for r in self._state.get("recentFiles", []):
            rp = existing_file(r.get("path")) if isinstance(r, dict) else None
            if rp:
                p_obj = Path(rp)
                try:
                    st = p_obj.stat()
                except OSError:
                    continue
                out.append(
                    {
                        "path": rp,
                        "name": p_obj.name,
                        "docKind": classify_office_ext(p_obj),
                        "ext": p_obj.suffix.lower(),
                        "parentDir": str(p_obj.parent),
                        "sizeBytes": st.st_size,
                        "modifiedAt": dt.datetime.fromtimestamp(st.st_mtime).strftime(
                            "%Y-%m-%d %H:%M"
                        ),
                    }
                )
        return out

    def push_undo_snapshot(self, file_path: str, summary: str) -> None:
        norm = self.norm_path(file_path)
        src = Path(norm)
        if not src.is_file():
            return
        ext = src.suffix.lower() or ".bak"
        file_hash = hashlib.sha1(norm.encode("utf-8")).hexdigest()[:12]
        stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        backup_path = self.backups_dir / f"{file_hash}_{stamp}{ext}"
        shutil.copy2(src, backup_path)

        expired = []
        try:
            with state_transaction(self.data_dir) as state:
                stack = state.setdefault("undoHistory", {}).setdefault(norm, [])
                stack.append({
                    "backupPath": str(backup_path),
                    "summary": summary,
                    "createdAt": dt.datetime.now().strftime("%H:%M:%S"),
                })
                expired = stack[:-MAX_UNDO_PER_FILE]
                del stack[:-MAX_UNDO_PER_FILE]
            self._state = state
        except Exception:
            backup_path.unlink(missing_ok=True)
            raise
        for item in expired:
            try:
                Path(item["backupPath"]).unlink(missing_ok=True)
            except OSError:
                pass

    def get_undo_info(self, file_path: Optional[str]) -> Dict[str, Any]:
        if not file_path:
            return {"canUndo": False, "undoCount": 0, "lastSummary": None}
        norm = self.norm_path(file_path)
        stack = [
            item
            for item in self._state.get("undoHistory", {}).get(norm, [])
            if Path(item.get("backupPath", "")).is_file()
        ]
        return {
            "canUndo": len(stack) > 0,
            "undoCount": len(stack),
            "lastSummary": stack[-1]["summary"] if stack else None,
        }

    def pop_and_restore_undo(self, file_path: str) -> Tuple[bool, str]:
        norm = self.norm_path(file_path)
        with state_transaction(self.data_dir) as state:
            undo_map = state.setdefault("undoHistory", {})
            stack = [item for item in undo_map.get(norm, []) if Path(item["backupPath"]).is_file()]
            if not stack:
                return False, "当前文档没有可撤销的修改记录。"
            last = stack.pop()
            backup = Path(last["backupPath"])
            # Keep the saved snapshot until both restoration and state commit succeed.
            with tempfile.NamedTemporaryFile(dir=Path(norm).parent, delete=False) as out:
                temp = Path(out.name)
            try:
                shutil.copy2(backup, temp)
                atomic_replace_file(temp, Path(norm))
            finally:
                temp.unlink(missing_ok=True)
            undo_map[norm] = stack
        self._state = state
        self.invalidate_cache(norm)
        try:
            backup.unlink(missing_ok=True)
        except OSError:
            pass
        return True, last.get("summary", "上次修改")

    def invalidate_cache(self, file_path: str) -> None:
        norm = self.norm_path(file_path)
        for k in [k for k in self.preview_cache if k[0] == norm]:
            self.preview_cache.pop(k, None)


# ============================================================================
# Workspace Discovery (All Office Formats)
# ============================================================================

SKIP_DIRS = {
    ".git",
    ".hg",
    ".svn",
    "node_modules",
    "__pycache__",
    ".venv",
    "venv",
    "env",
    ".gemini",
    "AppData",
    "$RECYCLE.BIN",
    "System Volume Information",
    "backups",
    "ppt_cache",
    "legacy_conv_cache",
}


def discover_office_files(
    extra_dirs: Optional[List[str]] = None, limit: int = 40
) -> List[Dict[str, Any]]:
    roots: List[Path] = []
    candidates = []
    if extra_dirs:
        candidates.extend(extra_dirs)
    candidates.append(os.getcwd())
    env_ws = os.environ.get("WORKSPACE_FOLDER") or os.environ.get("ANTIGRAVITY_WORKSPACE")
    if env_ws and Path(env_ws).is_dir():
        candidates.append(env_ws)

    seen_roots = set()
    for c in candidates:
        if not c:
            continue
        try:
            rp = Path(c).expanduser().resolve()
            if rp.is_dir() and str(rp) not in seen_roots:
                seen_roots.add(str(rp))
                roots.append(rp)
        except Exception:
            continue

    found: Dict[str, Tuple[float, int, Path]] = {}
    for root in roots:
        queue: List[Tuple[Path, int]] = [(root, 0)]
        visited = 0
        while queue and visited < 600:
            cur, depth = queue.pop(0)
            visited += 1
            try:
                with os.scandir(cur) as it:
                    for entry in it:
                        name = entry.name
                        if name.startswith("~$") or name.startswith("."):
                            continue
                        if entry.is_dir(follow_symlinks=False):
                            if depth < 4 and name not in SKIP_DIRS:
                                queue.append((Path(entry.path), depth + 1))
                        elif entry.is_file(follow_symlinks=False):
                            ext = Path(name).suffix.lower()
                            if ext in OFFICE_EXTS and ext not in DISCOVER_SKIP_COMMON_IMG:
                                st = entry.stat()
                                full = str(Path(entry.path).resolve())
                                found[full] = (st.st_mtime, st.st_size, Path(full))
            except OSError:
                continue

    primary_items = [x for x in found.values() if x[2].suffix.lower() in PRIMARY_DOC_EXTS]
    other_items = [x for x in found.values() if x[2].suffix.lower() not in PRIMARY_DOC_EXTS]
    primary_items.sort(key=lambda x: x[0], reverse=True)
    other_items.sort(key=lambda x: x[0], reverse=True)
    sorted_items = (primary_items[:28] + other_items[:12])[:limit]
    return [
        {
            "path": str(p),
            "name": p.name,
            "docKind": classify_office_ext(p),
            "ext": p.suffix.lower(),
            "parentDir": str(p.parent),
            "sizeBytes": sz,
            "modifiedAt": dt.datetime.fromtimestamp(mt).strftime("%Y-%m-%d %H:%M"),
        }
        for mt, sz, p in sorted_items
    ]


def list_directory_for_browser(dir_path: Optional[str] = None) -> Dict[str, Any]:
    shortcuts: List[Dict[str, str]] = []
    cwd = Path(os.getcwd()).resolve()
    shortcuts.append({"label": "当前工作区", "path": str(cwd)})

    home = Path.home()
    for label, sub in [("桌面", "Desktop"), ("文档", "Documents"), ("下载", "Downloads")]:
        sp = home / sub
        if sp.is_dir():
            shortcuts.append({"label": label, "path": str(sp.resolve())})

    drives: List[str] = []
    if os.name == "nt":
        for letter in "CDEFGHIJKLMNOPQRSTUVWXYZ":
            dp = f"{letter}:\\"
            if os.path.isdir(dp):
                drives.append(dp)

    target = Path(dir_path).expanduser().resolve() if dir_path else cwd
    if not target.is_dir():
        target = cwd

    dirs = []
    files = []
    try:
        with os.scandir(target) as it:
            for entry in it:
                name = entry.name
                if name.startswith("~$"):
                    continue
                try:
                    if entry.is_dir(follow_symlinks=False):
                        if not name.startswith(".") and name not in {"$RECYCLE.BIN", "System Volume Information"}:
                            dirs.append({"name": name, "path": str(Path(entry.path).resolve())})
                    elif entry.is_file(follow_symlinks=False):
                        ext = Path(name).suffix.lower()
                        if ext in OFFICE_EXTS:
                            st = entry.stat()
                            files.append(
                                {
                                    "name": name,
                                    "path": str(Path(entry.path).resolve()),
                                    "docKind": classify_office_ext(name),
                                    "ext": ext,
                                    "sizeBytes": st.st_size,
                                    "modifiedAt": dt.datetime.fromtimestamp(st.st_mtime).strftime(
                                        "%Y-%m-%d %H:%M"
                                    ),
                                }
                            )
                except OSError:
                    continue
    except OSError as exc:
        return {
            "currentDir": str(target),
            "parentDir": str(target.parent) if target.parent != target else None,
            "shortcuts": shortcuts,
            "drives": drives,
            "directories": [],
            "officeFiles": [],
            "error": str(exc),
        }

    dirs.sort(key=lambda d: d["name"].lower())
    files.sort(key=lambda f: f["modifiedAt"], reverse=True)
    parent = str(target.parent) if target.parent != target else None
    return {
        "currentDir": str(target),
        "parentDir": parent,
        "shortcuts": shortcuts,
        "drives": drives,
        "directories": dirs[:200],
        "officeFiles": files[:200],
    }


# ============================================================================
# Legacy Office Converter (.doc -> .docx, .xls -> .xlsx, .ppt -> .pptx)
# ============================================================================


def convert_legacy_office(
    src_path: Path, target_ext: str, cache_dir: Optional[Path] = None, save_beside: bool = False
) -> Path:
    target_ext = target_ext.lstrip(".")
    st = src_path.stat()
    if not save_beside and cache_dir is not None:
        key = hashlib.sha1(
            f"{src_path.resolve()}|{st.st_mtime_ns}|{st.st_size}|{target_ext}".encode("utf-8")
        ).hexdigest()[:16]
        cached_out = cache_dir / f"{key}.{target_ext}"
        if cached_out.is_file():
            return cached_out

    soffice = find_soffice_cli()
    if not soffice:
        raise RuntimeError(f"未检测到 LibreOffice，无法转换旧版 {src_path.suffix} 文档。")

    with tempfile.TemporaryDirectory(prefix="os_conv_") as tmp_dir:
        tmp_p = Path(tmp_dir)
        profile_uri = (tmp_p / "lo_profile").resolve().as_uri()
        clean_env = os.environ.copy()
        clean_env.pop("PYTHONHOME", None)
        clean_env.pop("PYTHONPATH", None)
        cmd = [
            soffice,
            f"-env:UserInstallation={profile_uri}",
            "--headless",
            "--norestore",
            "--invisible",
            "--convert-to",
            target_ext,
            "--outdir",
            str(tmp_p),
            str(src_path),
        ]
        proc = subprocess.run(
            cmd,
            stdin=subprocess.DEVNULL,
            capture_output=True,
            text=True,
            timeout=60,
            env=clean_env,
            encoding="utf-8",
            errors="replace",
        )
        generated = tmp_p / f"{src_path.stem}.{target_ext}"
        if not generated.is_file():
            raise RuntimeError(f"格式转换失败：{proc.stderr.strip()[:180]}")

        if save_beside:
            dst = src_path.with_suffix(f".{target_ext}")
            shutil.copy2(generated, dst)
            return dst
        assert cache_dir is not None
        shutil.copy2(generated, cached_out)
        return cached_out


# ============================================================================
# Word Engine (.docx + legacy .doc/.rtf/.odt via cached conversion)
# ============================================================================

CJK_HAN_RE = re.compile(r"[\u4e00-\u9fff\u3400-\u4dbf\uf900-\ufaff]")
CJK_PUNCT_RE = re.compile(
    r"[\u3001-\u303f\uff01-\uff5e\u2014\u2015\u2018\u2019\u201c\u201d\u2026\u00b7]"
)
ASCII_WORD_RE = re.compile(r"[A-Za-z0-9]+(?:[-'./][A-Za-z0-9]+)*")
PLACEHOLDER_RE = re.compile(
    r"(【[^】]{0,60}(?:待填|填写|请填|姓名|高校|单位|院系|学号|邮箱|电话|资助|基金|此处)[^】]{0,60}】"
    r"|\[[^\]]{0,60}(?:待填|TODO|TBD)[^\]]{0,60}\]"
    r"|（[^）]{0,40}待填[^）]{0,40}）)"
)

STANDALONE_H1 = {
    "摘要",
    "内容提要",
    "abstract",
    "目录",
    "引言",
    "绪论",
    "前言",
    "结论",
    "结语",
    "参考文献",
    "references",
    "致谢",
    "作者基本信息",
    "作者简介",
}
RE_CN_H1 = re.compile(r"^(?:[一二三四五六七八九十百]+、|第[一二三四五六七八九十百0-9]+[章节篇部分][\s　:：]?)")
RE_CN_H2 = re.compile(r"^(?:（[一二三四五六七八九十]+）|\([一二三四五六七八九十]+\)|\d+\.\d+(?!\.\d)\s*\S)")
RE_CN_H3 = re.compile(r"^(?:\d+\.\d+\.\d+\s*\S|\d+[、\.]\s*\S)")
RE_APPENDIX = re.compile(r"^附录[A-Za-z0-9一二三四五六七八九十\s:：]*$")


def is_vmerge_continue(tc_el: etree._Element) -> bool:
    tc_pr = tc_el.find(w_tag("tcPr"))
    if tc_pr is None:
        return False
    vm = tc_pr.find(w_tag("vMerge"))
    if vm is None:
        return False
    val = vm.get(w_tag("val"))
    return val is None or val == "continue"


def iter_paragraph_t_elements(p_el: etree._Element) -> List[etree._Element]:
    t_list: List[etree._Element] = []

    def walk(node: etree._Element) -> None:
        tag = node.tag
        if tag in (f"{{{MC_NS}}}Fallback", w_tag("txbxContent"), w_tag("del")):
            return
        if tag == w_tag("t"):
            t_list.append(node)
            return
        for child in node:
            walk(child)

    walk(p_el)
    return t_list


def extract_paragraph_text(p_el: etree._Element) -> str:
    return "".join((t.text or "") for t in iter_paragraph_t_elements(p_el))


def paragraph_is_bold(p_el: etree._Element) -> bool:
    runs = p_el.findall(w_tag("r"))
    non_empty_runs = [r for r in runs if "".join((t.text or "") for t in r.findall(w_tag("t"))).strip()]
    if not non_empty_runs:
        return False
    for r in non_empty_runs:
        r_pr = r.find(w_tag("rPr"))
        if r_pr is None:
            return False
        b = r_pr.find(w_tag("b"))
        if b is None or b.get(w_tag("val")) in ("0", "false", "off"):
            return False
    return True


def parse_styles_heading_map(zf: zipfile.ZipFile) -> Dict[str, int]:
    style_levels: Dict[str, int] = {}
    if "word/styles.xml" not in zf.namelist():
        return style_levels
    try:
        root = etree.fromstring(zf.read("word/styles.xml"))
        for st in root.findall(w_tag("style")):
            sid = st.get(w_tag("styleId"), "")
            name_el = st.find(w_tag("name"))
            sname = (name_el.get(w_tag("val"), "") if name_el is not None else "").strip()
            lvl: Optional[int] = None
            m = re.match(r"^(?:heading|标题)\s*([1-6])$", sname, flags=re.IGNORECASE)
            if m:
                lvl = int(m.group(1))
            else:
                p_pr = st.find(w_tag("pPr"))
                if p_pr is not None:
                    ol = p_pr.find(w_tag("outlineLvl"))
                    if ol is not None:
                        try:
                            v = int(ol.get(w_tag("val"), "9"))
                            if 0 <= v <= 5:
                                lvl = v + 1
                        except ValueError:
                            pass
            if sid and lvl is not None:
                style_levels[sid] = lvl
    except Exception:
        pass
    return style_levels


def detect_heading_level(
    p_el: etree._Element, text: str, style_levels: Dict[str, int]
) -> Optional[int]:
    stripped = text.strip()
    if not stripped or len(stripped) > 90:
        return None
    p_pr = p_el.find(w_tag("pPr"))
    if p_pr is not None:
        p_style = p_pr.find(w_tag("pStyle"))
        if p_style is not None:
            sid = p_style.get(w_tag("val"), "")
            if sid in style_levels:
                return style_levels[sid]
        ol = p_pr.find(w_tag("outlineLvl"))
        if ol is not None:
            try:
                v = int(ol.get(w_tag("val"), "9"))
                if 0 <= v <= 5:
                    return v + 1
            except ValueError:
                pass

    compact = re.sub(r"\s+", "", stripped).lower()
    if compact in STANDALONE_H1 or RE_APPENDIX.match(stripped):
        return 1
    if len(stripped) <= 68:
        if RE_CN_H1.match(stripped):
            return 1
        if RE_CN_H2.match(stripped):
            return 2
        if RE_CN_H3.match(stripped) and paragraph_is_bold(p_el) and len(stripped) <= 50:
            if not stripped.endswith(("。", "；", ".")):
                return 3
    return None


def compute_text_metrics(texts: List[str]) -> Dict[str, int]:
    joined = "\n".join(texts)
    cjk_han = len(CJK_HAN_RE.findall(joined))
    cjk_punct = len(CJK_PUNCT_RE.findall(joined))
    en_words = len(ASCII_WORD_RE.findall(joined))
    chars_no_spaces = len(re.sub(r"\s+", "", joined))
    chars_with_spaces = sum(len(t) for t in texts)
    return {
        "cjkHan": cjk_han,
        "cjkPunct": cjk_punct,
        "cjkWithPunct": cjk_han + cjk_punct,
        "enWords": en_words,
        "msWordCount": cjk_han + cjk_punct + en_words,
        "charsNoSpaces": chars_no_spaces,
        "charsWithSpaces": chars_with_spaces,
    }


def insert_bookmark_anchor(
    p_el: etree._Element, bm_id: int, anchor_name: str
) -> None:
    bm_start = etree.Element(w_tag("bookmarkStart"))
    bm_start.set(w_tag("id"), str(bm_id))
    bm_start.set(w_tag("name"), anchor_name)
    bm_end = etree.Element(w_tag("bookmarkEnd"))
    bm_end.set(w_tag("id"), str(bm_id))
    p_pr = p_el.find(w_tag("pPr"))
    if p_pr is not None:
        idx = list(p_el).index(p_pr) + 1
        p_el.insert(idx, bm_start)
        p_el.insert(idx + 1, bm_end)
    else:
        p_el.insert(0, bm_start)
        p_el.insert(1, bm_end)


def resolve_effective_docx_path(file_path: str, state: StateManager) -> Tuple[Path, bool]:
    orig = Path(file_path).expanduser().resolve()
    if orig.suffix.lower() == ".docx":
        return orig, True
    conv = convert_legacy_office(orig, "docx", cache_dir=state.legacy_cache_dir, save_beside=False)
    return conv, False


def prepare_preview_docx_bytes(file_path: str, state: StateManager) -> bytes:
    norm = state.norm_path(file_path)
    orig_p = Path(norm)
    st = orig_p.stat()
    cache_key = (norm, st.st_mtime_ns, st.st_size)
    if cache_key in state.preview_cache:
        return state.preview_cache[cache_key]

    docx_p, _ = resolve_effective_docx_path(norm, state)
    with zipfile.ZipFile(docx_p, "r") as zin:
        doc_xml = zin.read("word/document.xml")
        root = etree.fromstring(doc_xml)
        body = root.find(w_tag("body"))
        bm_id = 9800000
        if body is not None:
            p_idx = 0
            t_idx = 0
            for child in list(body):
                if child.tag == w_tag("p"):
                    bm_id += 1
                    insert_bookmark_anchor(child, bm_id, f"__ws_p_{p_idx}")
                    p_idx += 1
                elif child.tag == w_tag("tbl"):
                    for r_idx, tr in enumerate(child.findall(w_tag("tr"))):
                        for c_idx, tc in enumerate(tr.findall(w_tag("tc"))):
                            if is_vmerge_continue(tc):
                                continue
                            for cp_idx, cp in enumerate(tc.findall(w_tag("p"))):
                                bm_id += 1
                                insert_bookmark_anchor(
                                    cp,
                                    bm_id,
                                    f"__ws_t_{t_idx}_r_{r_idx}_c_{c_idx}_p_{cp_idx}",
                                )
                    t_idx += 1

        new_doc_xml = etree.tostring(
            root, xml_declaration=True, encoding="UTF-8", standalone=True
        )
        out_buf = io.BytesIO()
        with zipfile.ZipFile(out_buf, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == "word/document.xml":
                    zout.writestr(item, new_doc_xml)
                else:
                    zout.writestr(item, zin.read(item.filename))

    result_bytes = out_buf.getvalue()
    if len(state.preview_cache) >= 4:
        oldest_key = next(iter(state.preview_cache))
        state.preview_cache.pop(oldest_key, None)
    state.preview_cache[cache_key] = result_bytes
    return result_bytes


def analyze_word_document(
    file_path: str, state: StateManager, include_nodes: bool = False
) -> Dict[str, Any]:
    orig_p = Path(file_path).expanduser().resolve()
    if not orig_p.is_file():
        raise FileNotFoundError(f"找不到指定的 Word 文档：{orig_p}")

    st = orig_p.stat()
    docx_p, is_native_docx = resolve_effective_docx_path(str(orig_p), state)

    with zipfile.ZipFile(docx_p, "r") as zf:
        style_levels = parse_styles_heading_map(zf)
        root = etree.fromstring(zf.read("word/document.xml"))

    body = root.find(w_tag("body"))
    body_texts: List[str] = []
    table_texts: List[str] = []
    outline: List[Dict[str, Any]] = []
    placeholders: List[Dict[str, Any]] = []
    nodes: Dict[str, Dict[str, Any]] = {}

    non_empty_paras = 0
    total_paras = 0
    table_count = 0
    image_count = len(root.findall(f".//{w_tag('drawing')}")) + len(
        root.findall(f".//{w_tag('pict')}")
    )

    if body is not None:
        p_idx = 0
        t_idx = 0
        for child in body:
            if child.tag == w_tag("p"):
                total_paras += 1
                txt = extract_paragraph_text(child)
                body_texts.append(txt)
                if txt.strip():
                    non_empty_paras += 1
                anchor_id = f"__ws_p_{p_idx}"
                node_id = f"p:{p_idx}"
                label = f"正文第 {p_idx + 1} 段"

                lvl = detect_heading_level(child, txt, style_levels)
                if lvl is not None:
                    outline.append(
                        {
                            "anchorId": anchor_id,
                            "nodeId": node_id,
                            "level": lvl,
                            "text": txt.strip(),
                        }
                    )
                for m in PLACEHOLDER_RE.finditer(txt):
                    placeholders.append(
                        {
                            "token": m.group(0),
                            "anchorId": anchor_id,
                            "nodeId": node_id,
                            "location": label,
                            "preview": txt.strip()[:90],
                        }
                    )
                if include_nodes:
                    nodes[anchor_id] = {
                        "nodeId": node_id,
                        "anchorId": anchor_id,
                        "kind": "paragraph",
                        "label": label,
                        "text": txt,
                    }
                p_idx += 1

            elif child.tag == w_tag("tbl"):
                table_count += 1
                for r_idx, tr in enumerate(child.findall(w_tag("tr"))):
                    for c_idx, tc in enumerate(tr.findall(w_tag("tc"))):
                        if is_vmerge_continue(tc):
                            continue
                        cell_paras = tc.findall(w_tag("p"))
                        cell_para_texts = [extract_paragraph_text(cp) for cp in cell_paras]
                        table_texts.extend(cell_para_texts)
                        loc_label = f"表 {t_idx + 1} · 第 {r_idx + 1} 行第 {c_idx + 1} 列"
                        for cp_idx, cp_txt in enumerate(cell_para_texts):
                            anchor_id = f"__ws_t_{t_idx}_r_{r_idx}_c_{c_idx}_p_{cp_idx}"
                            node_id = f"t:{t_idx}:r:{r_idx}:c:{c_idx}:p:{cp_idx}"
                            for m in PLACEHOLDER_RE.finditer(cp_txt):
                                placeholders.append(
                                    {
                                        "token": m.group(0),
                                        "anchorId": anchor_id,
                                        "nodeId": node_id,
                                        "location": loc_label,
                                        "preview": cp_txt.strip()[:90],
                                    }
                                )
                            if include_nodes:
                                nodes[anchor_id] = {
                                    "nodeId": node_id,
                                    "anchorId": anchor_id,
                                    "kind": "cell",
                                    "label": loc_label
                                    if len(cell_paras) <= 1
                                    else f"{loc_label}（第 {cp_idx + 1} 段）",
                                    "text": cp_txt,
                                }
                t_idx += 1

    body_m = compute_text_metrics(body_texts)
    table_m = compute_text_metrics(table_texts)
    total_m = compute_text_metrics(body_texts + table_texts)

    unique_tokens: Dict[str, Dict[str, Any]] = {}
    for ph in placeholders:
        tok = ph["token"]
        if tok not in unique_tokens:
            unique_tokens[tok] = {
                "token": tok,
                "count": 1,
                "firstAnchorId": ph["anchorId"],
                "firstLocation": ph["location"],
            }
        else:
            unique_tokens[tok]["count"] += 1

    page_info = {"widthMm": 210.0, "heightMm": 297.0, "marginsCm": {}}
    if body is not None:
        sect_pr = body.find(w_tag("sectPr"))
        if sect_pr is not None:
            pg_sz = sect_pr.find(w_tag("pgSz"))
            if pg_sz is not None:
                try:
                    w_twips = int(pg_sz.get(w_tag("w"), "11906"))
                    h_twips = int(pg_sz.get(w_tag("h"), "16838"))
                    page_info["widthMm"] = round(w_twips * 25.4 / 1440.0, 1)
                    page_info["heightMm"] = round(h_twips * 25.4 / 1440.0, 1)
                except ValueError:
                    pass
            pg_mar = sect_pr.find(w_tag("pgMar"))
            if pg_mar is not None:
                margins = {}
                for side in ("top", "bottom", "left", "right"):
                    try:
                        tw = int(pg_mar.get(w_tag(side), "1440"))
                        margins[side] = round(tw * 2.54 / 1440.0, 2)
                    except ValueError:
                        pass
                page_info["marginsCm"] = margins

    res: Dict[str, Any] = {
        "docKind": "word",
        "canEdit": is_native_docx,
        "legacyUpgradeExt": None if is_native_docx else ".docx",
        "fileInfo": {
            "path": str(orig_p),
            "name": orig_p.name,
            "parentDir": str(orig_p.parent),
            "sizeBytes": st.st_size,
            "mtimeNs": st.st_mtime_ns,
            "modifiedAt": dt.datetime.fromtimestamp(st.st_mtime).strftime(
                "%Y-%m-%d %H:%M:%S"
            ),
            "ext": orig_p.suffix.lower(),
            "pageSetup": page_info,
        },
        "stats": {
            "cjkHanTotal": total_m["cjkHan"],
            "cjkHanBody": body_m["cjkHan"],
            "cjkHanTables": table_m["cjkHan"],
            "cjkWithPunctTotal": total_m["cjkWithPunct"],
            "cjkWithPunctBody": body_m["cjkWithPunct"],
            "msWordTotal": total_m["msWordCount"],
            "msWordBody": body_m["msWordCount"],
            "enWordsTotal": total_m["enWords"],
            "charsNoSpaces": total_m["charsNoSpaces"],
            "charsWithSpaces": total_m["charsWithSpaces"],
            "paragraphCount": non_empty_paras,
            "totalParagraphElements": total_paras,
            "tableCount": table_count,
            "imageCount": image_count,
            "placeholderCount": len(placeholders),
        },
        "outline": outline,
        "placeholders": placeholders,
        "uniquePlaceholders": list(unique_tokens.values()),
    }
    if include_nodes:
        res["nodes"] = nodes
    return res


# ---------------- Word Lossless Run Surgery ----------------


def set_wt_text(t_el: etree._Element, value: str) -> None:
    t_el.text = value
    if value and (
        value[0].isspace() or value[-1].isspace() or "  " in value or "\n" in value
    ):
        t_el.set(f"{{{XML_NS}}}space", "preserve")
    elif f"{{{XML_NS}}}space" in t_el.attrib and not value:
        del t_el.attrib[f"{{{XML_NS}}}space"]


def is_pure_text_run(r_el: etree._Element) -> bool:
    if r_el.tag != w_tag("r"):
        return False
    allowed = {w_tag("rPr"), w_tag("t")}
    return all(ch.tag in allowed for ch in r_el)


def apply_span_replacement_to_paragraph(
    p_el: etree._Element,
    start: int,
    end: int,
    inserted: str,
    fallback_rpr: Optional[etree._Element] = None,
) -> bool:
    t_nodes = iter_paragraph_t_elements(p_el)
    if not t_nodes:
        if not inserted:
            return False
        new_r = etree.Element(w_tag("r"))
        p_pr = p_el.find(w_tag("pPr"))
        p_rpr = p_pr.find(w_tag("rPr")) if p_pr is not None else None
        source_rpr = p_rpr if p_rpr is not None else fallback_rpr
        if source_rpr is not None:
            cloned_rpr = copy.deepcopy(source_rpr)
            cloned_rpr.tag = w_tag("rPr")
            new_r.append(cloned_rpr)
        new_t = etree.SubElement(new_r, w_tag("t"))
        set_wt_text(new_t, inserted)
        p_el.append(new_r)
        return True

    spans: List[Tuple[int, int, etree._Element]] = []
    pos = 0
    for t_el in t_nodes:
        txt = t_el.text or ""
        spans.append((pos, pos + len(txt), t_el))
        pos += len(txt)

    anchor_idx = 0
    if start < end:
        for idx, (a, b, _) in enumerate(spans):
            if a < end and b > start:
                anchor_idx = idx
                break
    else:
        for idx, (a, b, _) in enumerate(spans):
            if a < start <= b or (start == 0 and idx == 0):
                anchor_idx = idx
                break
        else:
            anchor_idx = len(spans) - 1

    kept_t_count = len(spans)
    for idx, (a, b, t_el) in enumerate(spans):
        orig = t_el.text or ""
        ln = len(orig)
        cut_start = max(0, min(ln, start - a))
        cut_end = max(0, min(ln, end - a))
        before = orig[:cut_start]
        after = orig[cut_end:]
        new_val = (before + inserted + after) if idx == anchor_idx else (before + after)
        set_wt_text(t_el, new_val)

        if new_val == "" and kept_t_count > 1 and idx != anchor_idx:
            parent = t_el.getparent()
            if parent is not None and is_pure_text_run(parent):
                grand = parent.getparent()
                if grand is not None and len(parent.findall(w_tag("t"))) == 1:
                    grand.remove(parent)
                    kept_t_count -= 1

    return True


def lossless_update_paragraph(
    p_el: etree._Element,
    new_text: str,
    fallback_rpr: Optional[etree._Element] = None,
) -> Tuple[bool, str, str]:
    clean_new = new_text.replace("\r\n", "\n").replace("\r", "\n")
    old_text = extract_paragraph_text(p_el)
    if old_text == clean_new:
        return False, old_text, clean_new

    old_len = len(old_text)
    new_len = len(clean_new)
    prefix = 0
    min_len = min(old_len, new_len)
    while prefix < min_len and old_text[prefix] == clean_new[prefix]:
        prefix += 1

    suffix = 0
    max_suffix = min(old_len - prefix, new_len - prefix)
    while (
        suffix < max_suffix
        and old_text[old_len - 1 - suffix] == clean_new[new_len - 1 - suffix]
    ):
        suffix += 1

    changed = apply_span_replacement_to_paragraph(
        p_el,
        prefix,
        old_len - suffix,
        clean_new[prefix : new_len - suffix],
        fallback_rpr=fallback_rpr,
    )
    return changed, old_text, clean_new


def lossless_replace_substring_in_paragraph(
    p_el: etree._Element, find_str: str, replace_str: str, match_all: bool = True
) -> int:
    if not find_str:
        return 0
    count = 0
    search_from = 0
    while True:
        cur_text = extract_paragraph_text(p_el)
        idx = cur_text.find(find_str, search_from)
        if idx < 0:
            break
        apply_span_replacement_to_paragraph(
            p_el, idx, idx + len(find_str), replace_str
        )
        count += 1
        if not match_all:
            break
        search_from = idx + len(replace_str)
    return count


def find_nearby_rpr(container: etree._Element) -> Optional[etree._Element]:
    cur: Optional[etree._Element] = container
    while cur is not None:
        r_pr = cur.find(f".//{w_tag('r')}/{w_tag('rPr')}")
        if r_pr is not None:
            return r_pr
        cur = cur.getparent()
    return None


def resolve_paragraph_by_node_id(
    body: etree._Element, node_id: str
) -> Tuple[etree._Element, str]:
    if node_id.startswith("p:"):
        target_p = int(node_id.split(":")[1])
        p_elements = [ch for ch in body if ch.tag == w_tag("p")]
        if not (0 <= target_p < len(p_elements)):
            raise ValueError(f"段落索引超出范围：{node_id}")
        return p_elements[target_p], f"正文第 {target_p + 1} 段"

    m = re.match(r"^t:(\d+):r:(\d+):c:(\d+):p:(\d+)$", node_id)
    if m:
        ti, ri, ci, pi = (int(x) for x in m.groups())
        tables = [ch for ch in body if ch.tag == w_tag("tbl")]
        rows = tables[ti].findall(w_tag("tr"))
        cols = rows[ri].findall(w_tag("tc"))
        paras = cols[ci].findall(w_tag("p"))
        return paras[pi], f"表 {ti + 1} 第 {ri + 1} 行第 {ci + 1} 列"

    raise ValueError(f"无法识别的节点 ID 格式：{node_id}")


def edit_docx_file(
    file_path: str,
    state: StateManager,
    node_updates: Optional[List[Dict[str, str]]] = None,
    replacements: Optional[List[Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    norm = state.norm_path(file_path)
    p = Path(norm)
    if p.suffix.lower() != ".docx":
        raise ValueError("旧版文档请先点击「另存升级为 .docx」后再执行无损修改。")

    node_updates = node_updates or []
    replacements = replacements or []
    if not node_updates and not replacements:
        return {"changed": False, "updatedNodes": 0, "replacedCount": 0}

    with zipfile.ZipFile(p, "r") as zin:
        xml_files: Dict[str, bytes] = {}
        for name in zin.namelist():
            if name == "word/document.xml" or re.match(
                r"^word/(?:header|footer)\d*\.xml$", name
            ):
                xml_files[name] = zin.read(name)

        doc_root = etree.fromstring(xml_files["word/document.xml"])
        body = doc_root.find(w_tag("body"))
        if body is None:
            raise RuntimeError("无效的 .docx 文件：缺少 <w:body>")

        updated_nodes = 0
        replaced_total = 0
        summaries: List[str] = []

        for upd in node_updates:
            nid = upd.get("node_id") or upd.get("nodeId") or ""
            new_txt = upd.get("new_text") if "new_text" in upd else upd.get("newText", "")
            p_el, loc_label = resolve_paragraph_by_node_id(body, nid)
            fb_rpr = find_nearby_rpr(p_el.getparent() if p_el.getparent() is not None else body)
            changed, _, _ = lossless_update_paragraph(
                p_el, str(new_txt), fallback_rpr=fb_rpr
            )
            if changed:
                updated_nodes += 1
                summaries.append(f"修改{loc_label}")

        modified_xmls: Dict[str, bytes] = {}
        if replacements:
            roots_map: Dict[str, etree._Element] = {"word/document.xml": doc_root}
            for xname, xbytes in xml_files.items():
                if xname != "word/document.xml":
                    roots_map[xname] = etree.fromstring(xbytes)

            for rep in replacements:
                f_str = str(rep.get("find", ""))
                r_str = str(rep.get("replace", ""))
                m_all = bool(rep.get("match_all", rep.get("matchAll", True)))
                if not f_str or f_str == r_str:
                    continue
                rep_hits = 0
                for xname, r_tree in roots_map.items():
                    for p_el in r_tree.findall(f".//{w_tag('p')}"):
                        hits = lossless_replace_substring_in_paragraph(
                            p_el, f_str, r_str, match_all=m_all
                        )
                        rep_hits += hits
                        if hits and not m_all:
                            break
                if rep_hits > 0:
                    replaced_total += rep_hits
                    short_f = f_str[:16] + ("…" if len(f_str) > 16 else "")
                    summaries.append(f"替换「{short_f}」({rep_hits}处)")

            for xname, r_tree in roots_map.items():
                if xname != "word/document.xml":
                    modified_xmls[xname] = etree.tostring(
                        r_tree, xml_declaration=True, encoding="UTF-8", standalone=True
                    )

        if updated_nodes == 0 and replaced_total == 0:
            return {"changed": False, "updatedNodes": 0, "replacedCount": 0, "summary": "未变更"}

        modified_xmls["word/document.xml"] = etree.tostring(
            doc_root, xml_declaration=True, encoding="UTF-8", standalone=True
        )

        summary_text = "；".join(summaries[:3])
        if len(summaries) > 3:
            summary_text += f" 等 {len(summaries)} 项"
        state.push_undo_snapshot(norm, summary_text or "内容快改")

        fd, tmp_name = tempfile.mkstemp(
            prefix=".office_studio_", suffix=".docx", dir=str(p.parent)
        )
        os.close(fd)
        tmp_path = Path(tmp_name)
        with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename in modified_xmls:
                    zout.writestr(item, modified_xmls[item.filename])
                else:
                    zout.writestr(item, zin.read(item.filename))

    try:
        atomic_replace_file(tmp_path, p, keep_source=False)
    finally:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass

    state.invalidate_cache(norm)
    return {
        "changed": True,
        "updatedNodes": updated_nodes,
        "replacedCount": replaced_total,
        "summary": summary_text,
    }


# ============================================================================
# Universal Office -> PDF Exporter (Word / Excel / PPT / CSV)
# ============================================================================


def get_pdf_page_count(pdf_path: Path) -> Optional[int]:
    try:
        import pypdf

        return len(pypdf.PdfReader(str(pdf_path)).pages)
    except Exception:
        try:
            import fitz

            fitz.TOOLS.mupdf_display_errors(False)
            with fitz.open(str(pdf_path)) as doc:
                return len(doc)
        except Exception:
            return None


def export_office_to_pdf(
    file_path: str, output_pdf_path: Optional[str] = None
) -> Dict[str, Any]:
    src = Path(file_path).expanduser().resolve()
    if not src.is_file():
        raise FileNotFoundError(f"找不到源文档：{src}")

    dst = (
        Path(output_pdf_path).expanduser().resolve()
        if output_pdf_path
        else src.with_suffix(".pdf")
    )
    dst.parent.mkdir(parents=True, exist_ok=True)
    t0 = time.perf_counter()
    ext = src.suffix.lower()
    if dst.suffix.lower() != ".pdf":
        raise ValueError("导出路径需要使用 .pdf 扩展名。")
    if ext == ".pdf":
        if dst != src:
            with tempfile.NamedTemporaryFile(dir=dst.parent, delete=False) as f:
                temp_pdf = Path(f.name)
            try:
                shutil.copy2(src, temp_pdf)
                atomic_replace_file(temp_pdf, dst)
            finally:
                temp_pdf.unlink(missing_ok=True)
        return {
            "ok": True, "pdfPath": str(dst), "pdfName": dst.name,
            "sizeBytes": dst.stat().st_size, "pageCount": get_pdf_page_count(dst),
            "engine": "原始 PDF", "elapsedSec": round(time.perf_counter() - t0, 2),
        }

    # Fast path 1: Images (.heic/.tiff/.psd/.bmp/.png/.jpg/...) -> PDF
    if ext in IMAGE_EXTS:
        convert_image_format(str(src), "pdf", output_path=dst)
        return {
            "ok": True,
            "pdfPath": str(dst),
            "pdfName": dst.name,
            "sizeBytes": dst.stat().st_size,
            "pageCount": get_pdf_page_count(dst),
            "engine": "Pillow 高精度图像转 PDF 引擎",
            "elapsedSec": round(time.perf_counter() - t0, 2),
        }

    # Fast path 2: E-books / XPS (.epub/.mobi/.fb2/.xps/.cbz) -> PDF via PyMuPDF
    if ext in EBOOK_FITZ_EXTS:
        import fitz

        fitz.TOOLS.mupdf_display_errors(False)
        with fitz.open(str(src)) as doc:
            if doc.is_reflowable:
                doc.layout(fitz.Rect(0, 0, 520, 720), fontsize=12.5)
            dst.write_bytes(doc.convert_to_pdf())
        return {
            "ok": True,
            "pdfPath": str(dst),
            "pdfName": dst.name,
            "sizeBytes": dst.stat().st_size,
            "pageCount": get_pdf_page_count(dst),
            "engine": "PyMuPDF 电子书排版引擎",
            "elapsedSec": round(time.perf_counter() - t0, 2),
        }

    errors: List[str] = []

    soffice = find_soffice_cli()
    if soffice:
        try:
            with tempfile.TemporaryDirectory(prefix="os_pdf_") as tmp_dir:
                tmp_p = Path(tmp_dir)
                profile_uri = (tmp_p / "lo_profile").resolve().as_uri()
                clean_env = os.environ.copy()
                clean_env.pop("PYTHONHOME", None)
                clean_env.pop("PYTHONPATH", None)
                cmd = [
                    soffice,
                    f"-env:UserInstallation={profile_uri}",
                    "--headless",
                    "--norestore",
                    "--invisible",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    str(tmp_p),
                    str(src),
                ]
                proc = subprocess.run(
                    cmd,
                    capture_output=True,
                    text=True,
                    timeout=90,
                    env=clean_env,
                    encoding="utf-8",
                    errors="replace",
                )
                generated = tmp_p / f"{src.stem}.pdf"
                if generated.is_file() and generated.stat().st_size > 0:
                    atomic_replace_file(generated, dst, keep_source=True)
                    elapsed = round(time.perf_counter() - t0, 2)
                    return {
                        "ok": True,
                        "pdfPath": str(dst),
                        "pdfName": dst.name,
                        "sizeBytes": dst.stat().st_size,
                        "pageCount": get_pdf_page_count(dst),
                        "engine": "LibreOffice 高保真排版引擎",
                        "elapsedSec": elapsed,
                    }
                errors.append(
                    f"LibreOffice exit={proc.returncode}: {proc.stderr.strip()[:160]}"
                )
        except Exception as exc:
            errors.append(f"LibreOffice: {exc}")

    # Timeout-guarded Word COM fallback for .docx/.doc
    if os.name == "nt" and src.suffix.lower() in (".docx", ".doc"):
        worker_code = (
            "import sys, pythoncom, win32com.client\n"
            "pythoncom.CoInitialize()\n"
            "w = win32com.client.DispatchEx('Word.Application')\n"
            "w.Visible = False; w.DisplayAlerts = 0\n"
            "try:\n"
            "    d = w.Documents.Open(sys.argv[1], False, True, False)\n"
            "    d.ExportAsFixedFormat(sys.argv[2], 17, False, 0, 0, 1, 1, 0, True, True, 1, True, True)\n"
            "    d.Close(0)\n"
            "finally:\n"
            "    w.Quit()\n"
        )
        try:
            proc = subprocess.run(
                [sys.executable, "-c", worker_code, str(src), str(dst)],
                capture_output=True,
                text=True,
                timeout=22,
                encoding="utf-8",
                errors="replace",
            )
            if proc.returncode == 0 and dst.is_file() and dst.stat().st_size > 0:
                elapsed = round(time.perf_counter() - t0, 2)
                return {
                    "ok": True,
                    "pdfPath": str(dst),
                    "pdfName": dst.name,
                    "sizeBytes": dst.stat().st_size,
                    "pageCount": get_pdf_page_count(dst),
                    "engine": "Microsoft Word 原生排版引擎",
                    "elapsedSec": elapsed,
                }
        except Exception as exc:
            errors.append(f"Word COM: {exc}")

    raise RuntimeError(
        "导出 PDF 失败（请确认目标 PDF 未在阅读器中被锁定）：" + " | ".join(errors)
    )


# ============================================================================
# MCP Tools Manifest & Unified Office Studio Dispatcher
# ============================================================================

PANE_META = {
    "ui": {
        "resourceUri": APP_URI,
        "visibility": ["model", "app"],
    },
    "ui/resourceUri": APP_URI,
    "com.google.antigravity/ui": {
        "entrypoints": [
            {"type": "aux_pane", "title": "全能文件预览"},
            {"type": "global", "title": "全能预览工作台"},
        ]
    },
}

APP_ONLY_META = {
    "ui": {
        "visibility": ["app"],
    }
}


def build_tools_manifest() -> List[Dict[str, Any]]:
    return [
        {
            "name": "open_word_studio",
            "title": "Office 预览器",
            "description": (
                "在右侧辅助面板（Office 预览器）或全屏工作台中打开本地 Office 办公文档，"
                "全面支持 Word (.docx/.doc/.rtf/.odt)、Excel 表格 (.xlsx/.xlsm/.xls/.csv/.tsv) "
                "与 PowerPoint 演示文稿 (.pptx/.ppt/.odp) 的高保真预览、双击无损改写、本机资源管理器选文件与一键导出 PDF。"
                "生成或更新任何 Office 文件后请立即调用本工具自动为用户打开右侧预览。"
            ),
            "inputSchema": {
                "type": "object",
                "properties": {
                    "file_path": {
                        "type": "string",
                        "description": "可选。要打开预览的本地 Office 文件路径（.docx/.doc/.xlsx/.xls/.csv/.pptx/.ppt 等）。",
                    },
                    "focus_query": {
                        "type": "string",
                        "description": "可选。打开后自动定位的章节标题、工作表名、幻灯片页码或关键词。",
                    },
                    "workspace_dir": {
                        "type": "string",
                        "description": "可选。扫描候选 Office 文件的工作区目录。",
                    },
                },
            },
            "_meta": PANE_META,
        },
        {
            "name": "inspect_docx",
            "title": "检查 Office 文档结构、字数、工作表或幻灯片摘要",
            "description": (
                "读取本地 Word / Excel / PPT 文档的结构化元数据（Word 双轨字数/章节大纲/待填项、"
                "Excel 工作表列表/行列维度/公式数、或 PPT 幻灯片页数/各页标题与备注）。"
            ),
            "inputSchema": {
                "type": "object",
                "properties": {
                    "file_path": {
                        "type": "string",
                        "description": "本地 Office 文件路径（支持 .docx/.doc/.xlsx/.xls/.csv/.pptx/.ppt）。",
                    },
                    "sheet_name": {
                        "type": "string",
                        "description": "可选。Excel 文件指定检查的工作表名称。",
                    },
                },
                "required": ["file_path"],
            },
        },
        {
            "name": "edit_docx_text",
            "title": "无损修改 Word / Excel / PPT 文档内容",
            "description": (
                "对本地 .docx（段落/表格/批量替换）、.xlsx/.csv（指定单元格）或 .pptx（指定幻灯片文本框）"
                "执行 100% 保留原有排版、公式与样式的无损写回，并自动保存可撤销快照。"
            ),
            "inputSchema": {
                "type": "object",
                "properties": {
                    "file_path": {"type": "string", "description": "要修改的本地 Office 文件路径。"},
                    "replacements": {
                        "type": "array",
                        "description": "Word 文档批量无损查找替换列表。",
                        "items": {
                            "type": "object",
                            "properties": {
                                "find": {"type": "string"},
                                "replace": {"type": "string"},
                                "match_all": {"type": "boolean", "default": True},
                            },
                            "required": ["find", "replace"],
                        },
                    },
                    "node_updates": {
                        "type": "array",
                        "description": "Word 或 PPT 按精确节点 ID 无损更新文字。",
                        "items": {
                            "type": "object",
                            "properties": {
                                "node_id": {"type": "string"},
                                "new_text": {"type": "string"},
                            },
                            "required": ["node_id", "new_text"],
                        },
                    },
                    "sheet_name": {"type": "string", "description": "Excel 目标工作表名称。"},
                    "excel_updates": {
                        "type": "array",
                        "description": "Excel/CSV 单元格更新列表（row/col 从 0 开始）。",
                        "items": {
                            "type": "object",
                            "properties": {
                                "row": {"type": "integer"},
                                "col": {"type": "integer"},
                                "value": {"type": "string"},
                            },
                            "required": ["row", "col", "value"],
                        },
                    },
                },
                "required": ["file_path"],
            },
        },
        {
            "name": "export_docx_pdf",
            "title": "将 Word / Excel / PPT 文档一键导出为高保真 PDF",
            "description": "将本地 Word、Excel 或 PowerPoint 文档高保真导出为 PDF 并返回页数与体积。",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "file_path": {"type": "string", "description": "源 Office 文件路径。"},
                    "output_pdf_path": {"type": "string", "description": "可选。导出目标 .pdf 路径。"},
                },
                "required": ["file_path"],
            },
        },
        # ---------------- App-only UI RPC tools ----------------
        {
            "name": "app_get_doc_bundle",
            "title": "Load full Office document bundle for UI",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "file_path": {"type": "string"},
                    "sheet_name": {"type": "string"},
                    "workspace_dir": {"type": "string"},
                },
            },
            "_meta": APP_ONLY_META,
        },
        {
            "name": "app_read_docx_chunk",
            "title": "Stream anchor-injected DOCX binary chunk",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "file_path": {"type": "string"},
                    "chunk_index": {"type": "integer", "default": 0},
                },
                "required": ["file_path"],
            },
            "_meta": APP_ONLY_META,
        },
        {
            "name": "app_read_excel_sheet",
            "title": "Switch or reload Excel sheet",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "file_path": {"type": "string"},
                    "sheet_name": {"type": "string"},
                    "max_rows": {"type": "integer", "default": 500},
                },
                "required": ["file_path"],
            },
            "_meta": APP_ONLY_META,
        },
        {
            "name": "app_update_excel_cells",
            "title": "Lossless Excel/CSV cell update",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "file_path": {"type": "string"},
                    "sheet_name": {"type": "string"},
                    "updates": {"type": "array"},
                },
                "required": ["file_path", "updates"],
            },
            "_meta": APP_ONLY_META,
        },
        {
            "name": "app_read_ppt_slide",
            "title": "Load Retina HD PNG for a PowerPoint slide",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "file_path": {"type": "string"},
                    "slide_index": {"type": "integer"},
                },
                "required": ["file_path", "slide_index"],
            },
            "_meta": APP_ONLY_META,
        },
        {
            "name": "app_update_ppt_node",
            "title": "Lossless PowerPoint text box update",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "file_path": {"type": "string"},
                    "node_id": {"type": "string"},
                    "new_text": {"type": "string"},
                    "active_slide": {"type": "integer", "default": 0},
                },
                "required": ["file_path", "node_id", "new_text"],
            },
            "_meta": APP_ONLY_META,
        },
        {
            "name": "app_update_node",
            "title": "Lossless Word node update",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "file_path": {"type": "string"},
                    "node_id": {"type": "string"},
                    "new_text": {"type": "string"},
                },
                "required": ["file_path", "node_id", "new_text"],
            },
            "_meta": APP_ONLY_META,
        },
        {
            "name": "app_batch_replace",
            "title": "Lossless Word batch find & replace",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "file_path": {"type": "string"},
                    "replacements": {"type": "array"},
                },
                "required": ["file_path", "replacements"],
            },
            "_meta": APP_ONLY_META,
        },
        {
            "name": "app_undo_edit",
            "title": "Undo last Office file edit",
            "inputSchema": {
                "type": "object",
                "properties": {"file_path": {"type": "string"}},
                "required": ["file_path"],
            },
            "_meta": APP_ONLY_META,
        },
        {
            "name": "app_export_pdf",
            "title": "Export active Office document to PDF",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "file_path": {"type": "string"},
                    "output_pdf_path": {"type": "string"},
                },
                "required": ["file_path"],
            },
            "_meta": APP_ONLY_META,
        },
        {
            "name": "app_upgrade_legacy_office",
            "title": "Convert legacy .doc/.xls/.ppt to modern .docx/.xlsx/.pptx beside original",
            "inputSchema": {
                "type": "object",
                "properties": {"file_path": {"type": "string"}},
                "required": ["file_path"],
            },
            "_meta": APP_ONLY_META,
        },
        {
            "name": "app_pick_native_file",
            "title": "Open native Windows Explorer file picker",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "initial_dir": {"type": "string"},
                    "filter_index": {"type": "integer", "default": 1},
                },
            },
            "_meta": APP_ONLY_META,
        },
        {
            "name": "app_reveal_in_explorer",
            "title": "Reveal file in Windows Explorer",
            "inputSchema": {
                "type": "object",
                "properties": {"file_path": {"type": "string"}},
                "required": ["file_path"],
            },
            "_meta": APP_ONLY_META,
        },
        {
            "name": "app_browse_files",
            "title": "Browse local directories for Office files",
            "inputSchema": {
                "type": "object",
                "properties": {"dir_path": {"type": "string"}},
            },
            "_meta": APP_ONLY_META,
        },
        {
            "name": "app_read_image_frame",
            "title": "Read multi-frame image page (TIFF/ICO/GIF)",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "file_path": {"type": "string"},
                    "frame_index": {"type": "integer", "default": 0},
                },
                "required": ["file_path"],
            },
            "_meta": APP_ONLY_META,
        },
        {
            "name": "app_convert_image",
            "title": "Convert HEIC/TIFF/PSD/EMF/BMP image to PNG/JPG/WebP/PDF",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "file_path": {"type": "string"},
                    "target_ext": {"type": "string"},
                },
                "required": ["file_path", "target_ext"],
            },
            "_meta": APP_ONLY_META,
        },
        {
            "name": "app_export_data_xlsx",
            "title": "Export Stata/SPSS/Parquet/SQLite/MAT dataset to .xlsx",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "file_path": {"type": "string"},
                    "sheet_name": {"type": "string"},
                },
                "required": ["file_path"],
            },
            "_meta": APP_ONLY_META,
        },
        {
            "name": "app_extract_archive",
            "title": "Extract zip/7z/tar archive beside original",
            "inputSchema": {
                "type": "object",
                "properties": {"file_path": {"type": "string"}},
                "required": ["file_path"],
            },
            "_meta": APP_ONLY_META,
        },
        {
            "name": "app_resolve_drop",
            "title": "Resolve dragged/pasted Chat Canvas file:// link, filename, or Explorer path",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "mimeData": {"type": "object"},
                    "fileName": {"type": "string"},
                    "filePath": {"type": "string"},
                    "fileSize": {"type": "integer"},
                },
            },
            "_meta": APP_ONLY_META,
        },
        {
            "name": "app_upload_dropped_chunk",
            "title": "Upload raw chunk for external dropped OS file",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "upload_id": {"type": "string"},
                    "file_name": {"type": "string"},
                    "chunk_index": {"type": "integer"},
                    "total_chunks": {"type": "integer"},
                    "chunk_base64": {"type": "string"},
                },
                "required": ["upload_id", "file_name", "chunk_index", "total_chunks", "chunk_base64"],
            },
            "_meta": APP_ONLY_META,
        },
        {
            "name": "app_check_external_open",
            "title": "Poll whether an AI conversation triggered open_word_studio on a new file",
            "inputSchema": {"type": "object", "properties": {}},
            "_meta": APP_ONLY_META,
        },
        {
            "name": "app_open_clipboard",
            "title": "Read copied Chat Canvas link / file / path from OS clipboard and resolve it",
            "inputSchema": {"type": "object", "properties": {}},
            "_meta": APP_ONLY_META,
        },
        {
            "name": "app_log_ui_event",
            "title": "Diagnostic log for UI drag/drop/paste events",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "event": {"type": "string"},
                    "detail": {"type": "string"},
                },
            },
            "_meta": APP_ONLY_META,
        },
        {
            "name": "app_get_conversation_radar",
            "title": "Scan recent interactive conversations and list their referenced local files",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "max_conversations": {"type": "integer", "default": 12},
                },
            },
            "_meta": APP_ONLY_META,
        },
        {
            "name": "app_toggle_drop_capsule",
            "title": "Toggle or inspect the native Windows OLE Floating Drop Capsule",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "enable": {"type": "boolean"},
                },
            },
            "_meta": APP_ONLY_META,
        },
    ]


class OfficeStudioMcpServer:
    def __init__(self, plugin_root: Path, data_dir: Path, html_path: Path):
        self.plugin_root = plugin_root
        self.data_dir = data_dir
        self.html_path = html_path
        self.state = StateManager(data_dir=data_dir, plugin_root=plugin_root)
        self.tools = build_tools_manifest()

    def read_app_html(self) -> str:
        override = os.environ.get("WORD_STUDIO_APP_HTML")
        target = Path(override) if override else self.html_path
        if not target.is_file():
            return (
                "<!doctype html><html><body style='font-family:sans-serif;padding:24px'>"
                f"<h3>Office 工作台 UI 尚未构建</h3><p>未找到：{target}</p></body></html>"
            )
        return target.read_text(encoding="utf-8")

    def _analyze_any_office(
        self,
        norm_path: str,
        include_full_bundle: bool = False,
        sheet_name: Optional[str] = None,
    ) -> Dict[str, Any]:
        ext = Path(norm_path).suffix.lower()
        kind = classify_office_ext(norm_path)

        if kind == "image":
            return analyze_image_file(
                norm_path, frame_index=0, include_image_data=include_full_bundle
            )

        if kind == "inspector":
            res = analyze_inspector_file(norm_path)
            if not include_full_bundle:
                res_light = copy.deepcopy(res)
                res_light.pop("fontBase64", None)
                return res_light
            return res

        if kind == "excel":
            max_r = 500 if include_full_bundle else 60
            if ext in DATA_GRID_EXTS:
                return analyze_scientific_data(
                    norm_path, sheet_name=sheet_name, max_rows=max_r
                )
            if ext in WPS_EXCEL_EXTS:
                conv_xlsx = convert_legacy_office(
                    Path(norm_path),
                    "xlsx",
                    cache_dir=self.state.legacy_cache_dir,
                    save_beside=False,
                )
                data = analyze_excel_or_csv(
                    str(conv_xlsx), sheet_name=sheet_name, max_rows=max_r
                )
                data["fileInfo"]["path"] = norm_path
                data["fileInfo"]["name"] = Path(norm_path).name
                data["canEdit"] = False
                data["legacyUpgradeExt"] = ".xlsx"
                return data
            return analyze_excel_or_csv(norm_path, sheet_name=sheet_name, max_rows=max_r)

        if kind == "ppt":
            if ext in EBOOK_FITZ_EXTS or ext in VISIO_EXTS:
                res = analyze_ebook_or_visio(norm_path, self.state.ppt_cache_dir)
            else:
                res = analyze_presentation(norm_path, self.state.ppt_cache_dir)
            if not include_full_bundle:
                res_light = copy.deepcopy(res)
                res_light.pop("initialSlidePngBase64", None)
                for s in res_light.get("slides", []):
                    s.pop("thumbJpegBase64", None)
                return res_light
            return res

        return analyze_word_document(norm_path, self.state, include_nodes=include_full_bundle)

    def _build_ui_payload(
        self,
        file_path: Optional[str],
        workspace_dir: Optional[str] = None,
        focus_query: Optional[str] = None,
        sheet_name: Optional[str] = None,
        include_full_bundle: bool = False,
        is_external: bool = False,
    ) -> Dict[str, Any]:
        self.state.reload_from_disk()
        snapshot = self.state._state
        chosen = file_path
        if chosen:
            chosen = self.state.norm_path(chosen)
            if not Path(chosen).is_file():
                raise FileNotFoundError(f"未找到指定的办公文档：{chosen}")
            self.state.record_open(chosen, is_external=is_external)
            if is_external:
                snapshot = self.state._state
        # Bind the handshake to this request before discovery or conversion.
        # A drop during that work must have a strictly later sequence.
        seq = external_sequence(snapshot)
        external_target = snapshot.get("externalOpenFile")
        recents = self.state.get_recent_files()
        known_ws: List[str] = self.state._state.get("knownWorkspaces") or []
        hint_dirs = [workspace_dir] if workspace_dir else []
        hint_dirs.extend(known_ws[:6])
        if file_path and Path(file_path).expanduser().parent.is_dir():
            fp_parent = Path(file_path).expanduser().resolve().parent
            hint_dirs.insert(0, str(fp_parent))
            if fp_parent.parent != fp_parent:
                hint_dirs.append(str(fp_parent.parent))
        hint_dirs.extend(r["parentDir"] for r in recents[:6])
        ws_files = discover_office_files(extra_dirs=hint_dirs)

        if not chosen:
            chosen = self.state.get_active_file()
            if not chosen and ws_files:
                chosen = ws_files[0]["path"]
                self.state.record_open(chosen, is_external=False)

        # Collect same-directory sibling files for 1-click horizontal switching bar!
        siblings: List[Dict[str, Any]] = []
        if chosen and Path(chosen).is_file():
            cp = Path(chosen)
            try:
                sib_raw = []
                with os.scandir(cp.parent) as it:
                    for entry in it:
                        if entry.name.startswith("~$") or entry.name.startswith(".") or not entry.is_file():
                            continue
                        ext = Path(entry.name).suffix.lower()
                        if (ext in OFFICE_EXTS and ext not in DISCOVER_SKIP_COMMON_IMG) or ext in {".md", ".tex"}:
                            st = entry.stat()
                            is_pri = 0 if ext in PRIMARY_DOC_EXTS else 1
                            sib_raw.append((is_pri, -st.st_mtime, Path(entry.path).resolve()))
                sib_raw.sort(key=lambda x: (x[0], x[1]))
                for _, _, sp in sib_raw[:18]:
                    siblings.append(
                        {
                            "path": str(sp),
                            "name": sp.name,
                            "docKind": classify_office_ext(sp),
                        }
                    )
            except OSError:
                pass

        payload: Dict[str, Any] = {
            "hasDocument": bool(chosen and Path(chosen).is_file()),
            "focusQuery": focus_query or "",
            "externalSeq": seq,
            "externalOpenFile": existing_file(external_target),
            "openRequestSeq": seq if is_external and file_path else None,
            "capsule": get_capsule_running_info(self.data_dir),
            "siblingFiles": siblings,
            "recentFiles": self.state.get_recent_files(),
            "workspaceFiles": ws_files,
            "undo": self.state.get_undo_info(chosen),
        }
        if payload["hasDocument"] and chosen:
            analysis = self._analyze_any_office(
                chosen, include_full_bundle=include_full_bundle, sheet_name=sheet_name
            )
            payload.update(analysis)
        return payload

    @staticmethod
    def _format_summary_text(payload: Dict[str, Any], prefix: str = "") -> str:
        if not payload.get("hasDocument"):
            ws_cnt = len(payload.get("workspaceFiles", []))
            return f"{prefix}已打开 Office 本地预览工作台（发现工作区候选办公文档 {ws_cnt} 个）。"

        fi = payload["fileInfo"]
        st = payload["stats"]
        kind = payload.get("docKind", "word")

        if kind == "image":
            return (
                f"{prefix}[图像与照片预览就绪] {fi['name']}\n"
                f"路径：{fi['path']}\n"
                f"规格：{st['format']} | {st['width']} × {st['height']} px | 色彩模式 {st['mode']} | "
                f"帧/页数 {st['frameCount']} | EXIF 拍摄属性 {st['exifCount']} 项"
            )

        if kind == "inspector":
            itype = payload.get("inspectorType", "file")
            if itype == "archive":
                return (
                    f"{prefix}[压缩归档透视就绪] {fi['name']}\n"
                    f"路径：{fi['path']} | 内含文件 {st['entryCount']} 项 | 解压后总大小 {st['totalUncompressed']:,} B"
                )
            if itype == "notebook":
                return (
                    f"{prefix}[Jupyter Notebook 预览就绪] {fi['name']}\n"
                    f"路径：{fi['path']} | 共 {st['cellCount']} 个单元格（代码 {st['codeCells']} / 文档 {st['mdCells']}）"
                )
            if itype == "font":
                return (
                    f"{prefix}[字体样张预览就绪] {fi['name']}\n"
                    f"字体族：{st['family']} ({st['subfamily']}) | 字形数 {st['glyphCount']:,}"
                )
            if itype == "text":
                return f"{prefix}[文本预览就绪] {fi['name']}（{st['lineCount']:,} 行，{st['charCount']:,} 字符）"
            return f"{prefix}[邮件/日程/名片预览就绪] {fi['name']} ({fi['path']})"

        if kind == "excel":
            sheets = "、".join(payload.get("sheetNames", [])[:8])
            return (
                f"{prefix}[Excel 表格预览就绪] {fi['name']}\n"
                f"路径：{fi['path']}\n"
                f"工作表（共 {st['sheetCount']} 个，当前「{payload.get('activeSheet')}」）：{sheets}\n"
                f"数据规模：{st['totalRows']} 行 × {st['totalCols']} 列 | "
                f"非空单元格 {st['nonEmptyCells']:,} | 数值项 {st['numericCells']:,} | 公式 {st['formulaCells']:,}"
            )

        if kind == "ppt":
            if Path(fi["path"]).suffix.lower() == ".pdf":
                return f"{prefix}[PDF 预览就绪] {fi['name']}（{st['slideCount']} 页）\n路径：{fi['path']}"
            titles = " / ".join(s["title"] for s in payload.get("slides", [])[:6])
            return (
                f"{prefix}[PPT 演示文稿预览就绪] {fi['name']}\n"
                f"路径：{fi['path']}\n"
                f"幻灯片规模：共 {st['slideCount']} 页 | 纯汉字 {st['cjkHanTotal']:,} 字 | 可编辑文本框段落 {st['editableTextBlocks']} 处\n"
                f"前序页面：{titles}"
            )

        ol = payload.get("outline", [])
        phs = payload.get("uniquePlaceholders", [])
        lines = [
            f"{prefix}[Word 文档预览就绪] {fi['name']}",
            f"路径：{fi['path']}",
            (
                f"字数统计：纯汉字 {st['cjkHanTotal']:,} 字（仅正文 {st['cjkHanBody']:,} 字） | "
                f"MS Word 字数 {st['msWordTotal']:,}（仅正文 {st['msWordBody']:,}） | "
                f"字符数（不计空格）{st['charsNoSpaces']:,}"
            ),
            (
                f"文档结构：正文非空段落 {st['paragraphCount']} 段 | "
                f"表格 {st['tableCount']} 张 | 插图 {st['imageCount']} 幅 | "
                f"大纲章节 {len(ol)} 项 | 待填占位符 {st['placeholderCount']} 处"
            ),
        ]
        if phs:
            tok_preview = "、".join(f"{item['token']}(×{item['count']})" for item in phs[:8])
            lines.append(f"待填项清单：{tok_preview}")
        return "\n".join(lines)

    def call_tool(self, name: str, args: Dict[str, Any]) -> Dict[str, Any]:
        try:
            if name == "open_word_studio":
                payload = self._build_ui_payload(
                    file_path=args.get("file_path"),
                    workspace_dir=args.get("workspace_dir"),
                    focus_query=args.get("focus_query"),
                    include_full_bundle=False,
                    is_external=bool(args.get("file_path")),
                )
                text = self._format_summary_text(payload)
                return {
                    "content": [{"type": "text", "text": text}],
                    "structuredContent": payload,
                }

            if name == "inspect_docx":
                fp = args.get("file_path")
                if not fp:
                    raise ValueError("缺少必填参数 file_path")
                norm = self.state.norm_path(fp)
                analysis = self._analyze_any_office(
                    norm, include_full_bundle=False, sheet_name=args.get("sheet_name")
                )
                analysis["hasDocument"] = True
                text = self._format_summary_text(analysis)
                return {
                    "content": [{"type": "text", "text": text}],
                    "structuredContent": analysis,
                }

            if name == "edit_docx_text":
                fp = args.get("file_path")
                if not fp:
                    raise ValueError("缺少必填参数 file_path")
                norm = self.state.norm_path(fp)
                kind = classify_office_ext(norm)
                if kind == "excel":
                    res = edit_spreadsheet_cells(
                        norm,
                        args.get("sheet_name"),
                        args.get("excel_updates") or [],
                        self.state.push_undo_snapshot,
                        atomic_replace_file,
                    )
                elif kind == "ppt":
                    res = edit_pptx_nodes(
                        norm,
                        args.get("node_updates") or [],
                        self.state.push_undo_snapshot,
                        atomic_replace_file,
                    )
                else:
                    res = edit_docx_file(
                        file_path=norm,
                        state=self.state,
                        node_updates=args.get("node_updates"),
                        replacements=args.get("replacements"),
                    )
                analysis = self._analyze_any_office(
                    norm, include_full_bundle=False, sheet_name=args.get("sheet_name")
                )
                analysis["hasDocument"] = True
                analysis["editResult"] = res
                analysis["undo"] = self.state.get_undo_info(norm)
                msg = f"已完成无损修改（{res.get('summary', 'ok')}）。\n" + self._format_summary_text(
                    analysis
                )
                return {
                    "content": [{"type": "text", "text": msg}],
                    "structuredContent": analysis,
                }

            if name in ("export_docx_pdf", "app_export_pdf"):
                fp = args["file_path"]
                pdf_res = export_office_to_pdf(fp, args.get("output_pdf_path"))
                pages_str = f"，共 {pdf_res['pageCount']} 页" if pdf_res.get("pageCount") else ""
                size_mb = round(pdf_res["sizeBytes"] / (1024 * 1024), 2)
                msg = (
                    f"PDF 导出成功：{pdf_res['pdfPath']}（{size_mb} MB{pages_str}，"
                    f"引擎：{pdf_res['engine']}，耗时 {pdf_res['elapsedSec']}s）"
                )
                return {
                    "content": [{"type": "text", "text": msg}],
                    "structuredContent": pdf_res,
                }

            # ---------------- App-only handlers ----------------
            if name == "app_get_doc_bundle":
                payload = self._build_ui_payload(
                    file_path=args.get("file_path"),
                    workspace_dir=args.get("workspace_dir"),
                    sheet_name=args.get("sheet_name"),
                    include_full_bundle=True,
                )
                return {
                    "content": [{"type": "text", "text": "ok"}],
                    "structuredContent": payload,
                }

            if name == "app_read_docx_chunk":
                fp = args["file_path"]
                chunk_idx = int(args.get("chunk_index", 0))
                raw_bytes = prepare_preview_docx_bytes(fp, self.state)
                total_bytes = len(raw_bytes)
                total_chunks = max(
                    1, (total_bytes + CHUNK_RAW_BYTES - 1) // CHUNK_RAW_BYTES
                )
                start = chunk_idx * CHUNK_RAW_BYTES
                end = min(total_bytes, start + CHUNK_RAW_BYTES)
                b64 = base64.b64encode(raw_bytes[start:end]).decode("ascii")
                return {
                    "content": [{"type": "text", "text": f"chunk {chunk_idx + 1}/{total_chunks}"}],
                    "structuredContent": {
                        "chunkIndex": chunk_idx,
                        "totalChunks": total_chunks,
                        "totalBytes": total_bytes,
                        "chunkBase64": b64,
                    },
                }

            if name == "app_read_excel_sheet":
                norm = self.state.norm_path(args["file_path"])
                ext = Path(norm).suffix.lower()
                max_r = int(args.get("max_rows", 500))
                if ext in DATA_GRID_EXTS:
                    data = analyze_scientific_data(
                        norm, sheet_name=args.get("sheet_name"), max_rows=max_r
                    )
                elif ext in WPS_EXCEL_EXTS:
                    conv_xlsx = convert_legacy_office(
                        Path(norm), "xlsx", cache_dir=self.state.legacy_cache_dir, save_beside=False
                    )
                    data = analyze_excel_or_csv(
                        str(conv_xlsx), sheet_name=args.get("sheet_name"), max_rows=max_r
                    )
                    data["fileInfo"]["path"] = norm
                    data["fileInfo"]["name"] = Path(norm).name
                    data["canEdit"] = False
                else:
                    data = analyze_excel_or_csv(
                        norm, sheet_name=args.get("sheet_name"), max_rows=max_r
                    )
                data["hasDocument"] = True
                data["undo"] = self.state.get_undo_info(norm)
                return {
                    "content": [{"type": "text", "text": "ok"}],
                    "structuredContent": data,
                }

            if name == "app_update_excel_cells":
                norm = self.state.norm_path(args["file_path"])
                sh_name = args.get("sheet_name")
                res = edit_spreadsheet_cells(
                    norm,
                    sh_name,
                    args.get("updates") or [],
                    self.state.push_undo_snapshot,
                    atomic_replace_file,
                )
                bundle = analyze_excel_or_csv(norm, sheet_name=sh_name, max_rows=500)
                bundle["hasDocument"] = True
                bundle["editResult"] = res
                bundle["undo"] = self.state.get_undo_info(norm)
                return {
                    "content": [{"type": "text", "text": res.get("summary", "ok")}],
                    "structuredContent": bundle,
                }

            if name == "app_read_ppt_slide":
                norm = self.state.norm_path(args["file_path"])
                ext = Path(norm).suffix.lower()
                s_idx = int(args["slide_index"])
                if ext in EBOOK_FITZ_EXTS or ext in VISIO_EXTS:
                    slot = ensure_ebook_or_visio_cache(Path(norm), self.state.ppt_cache_dir)
                else:
                    slot = ensure_rendered_slides_cache(Path(norm), self.state.ppt_cache_dir)
                png_b64 = read_hd_slide_png_base64(slot, s_idx)
                return {
                    "content": [{"type": "text", "text": f"slide {s_idx + 1}"}],
                    "structuredContent": {
                        "slideIndex": s_idx,
                        "imagePngBase64": png_b64,
                    },
                }

            if name == "app_update_ppt_node":
                norm = self.state.norm_path(args["file_path"])
                active_slide = int(args.get("active_slide", 0))
                res = edit_pptx_nodes(
                    norm,
                    [{"node_id": args["node_id"], "new_text": args["new_text"]}],
                    self.state.push_undo_snapshot,
                    atomic_replace_file,
                )
                bundle = analyze_presentation(norm, self.state.ppt_cache_dir)
                slot = ensure_rendered_slides_cache(Path(norm), self.state.ppt_cache_dir)
                bundle["activeSlideIndex"] = active_slide
                bundle["activeSlidePngBase64"] = read_hd_slide_png_base64(slot, active_slide)
                bundle["hasDocument"] = True
                bundle["editResult"] = res
                bundle["undo"] = self.state.get_undo_info(norm)
                return {
                    "content": [{"type": "text", "text": res.get("summary", "ok")}],
                    "structuredContent": bundle,
                }

            if name == "app_update_node":
                fp = args["file_path"]
                res = edit_docx_file(
                    file_path=fp,
                    state=self.state,
                    node_updates=[{"node_id": args["node_id"], "new_text": args["new_text"]}],
                )
                norm = self.state.norm_path(fp)
                bundle = analyze_word_document(norm, self.state, include_nodes=True)
                bundle["hasDocument"] = True
                bundle["editResult"] = res
                bundle["undo"] = self.state.get_undo_info(norm)
                return {
                    "content": [{"type": "text", "text": res.get("summary", "ok")}],
                    "structuredContent": bundle,
                }

            if name == "app_batch_replace":
                fp = args["file_path"]
                res = edit_docx_file(
                    file_path=fp,
                    state=self.state,
                    replacements=args.get("replacements", []),
                )
                norm = self.state.norm_path(fp)
                bundle = analyze_word_document(norm, self.state, include_nodes=True)
                bundle["hasDocument"] = True
                bundle["editResult"] = res
                bundle["undo"] = self.state.get_undo_info(norm)
                return {
                    "content": [{"type": "text", "text": res.get("summary", "ok")}],
                    "structuredContent": bundle,
                }

            if name == "app_undo_edit":
                norm = self.state.norm_path(args["file_path"])
                ok, restored_summary = self.state.pop_and_restore_undo(norm)
                bundle = self._analyze_any_office(norm, include_full_bundle=True)
                bundle["hasDocument"] = True
                bundle["undoResult"] = {"ok": ok, "restoredSummary": restored_summary}
                bundle["undo"] = self.state.get_undo_info(norm)
                return {
                    "content": [{"type": "text", "text": restored_summary}],
                    "structuredContent": bundle,
                }

            if name == "app_upgrade_legacy_office":
                src = Path(self.state.norm_path(args["file_path"]))
                kind = classify_office_ext(src)
                target_ext = {"word": "docx", "excel": "xlsx", "ppt": "pptx"}[kind]
                new_path = convert_legacy_office(src, target_ext, save_beside=True)
                self.state.record_open(str(new_path))
                payload = self._build_ui_payload(str(new_path), include_full_bundle=True)
                return {
                    "content": [{"type": "text", "text": str(new_path)}],
                    "structuredContent": payload,
                }

            if name == "app_pick_native_file":
                pick_res = pick_office_file_native(
                    initial_dir=args.get("initial_dir"),
                    filter_index=int(args.get("filter_index", 1)),
                    supported_extensions=OFFICE_EXTS,
                )
                if not pick_res.get("cancelled") and pick_res.get("filePath"):
                    self.state.record_open(pick_res["filePath"])
                return {
                    "content": [{"type": "text", "text": "ok"}],
                    "structuredContent": pick_res,
                }

            if name == "app_reveal_in_explorer":
                rev = reveal_in_windows_explorer(args["file_path"])
                return {
                    "content": [{"type": "text", "text": rev["path"]}],
                    "structuredContent": rev,
                }

            if name == "app_browse_files":
                listing = list_directory_for_browser(args.get("dir_path"))
                return {
                    "content": [{"type": "text", "text": listing["currentDir"]}],
                    "structuredContent": listing,
                }

            if name == "app_read_image_frame":
                norm = self.state.norm_path(args["file_path"])
                f_idx = int(args.get("frame_index", 0))
                img_data = analyze_image_file(norm, frame_index=f_idx, include_image_data=True)
                img_data["hasDocument"] = True
                return {
                    "content": [{"type": "text", "text": "ok"}],
                    "structuredContent": img_data,
                }

            if name == "app_convert_image":
                norm = self.state.norm_path(args["file_path"])
                conv_res = convert_image_format(norm, args["target_ext"])
                return {
                    "content": [{"type": "text", "text": conv_res["outputPath"]}],
                    "structuredContent": conv_res,
                }

            if name == "app_export_data_xlsx":
                norm = self.state.norm_path(args["file_path"])
                exp_res = export_scientific_data_to_xlsx(norm, args.get("sheet_name"))
                return {
                    "content": [{"type": "text", "text": exp_res["outputPath"]}],
                    "structuredContent": exp_res,
                }

            if name == "app_extract_archive":
                norm = self.state.norm_path(args["file_path"])
                ext_res = extract_archive_beside(norm)
                return {
                    "content": [{"type": "text", "text": ext_res["outputDir"]}],
                    "structuredContent": ext_res,
                }

            if name == "app_resolve_drop":
                self.state.reload_from_disk()
                resolved = resolve_dropped_item(
                    drop_data=args,
                    active_file=self.state.get_active_file(),
                    recent_files=self.state.get_recent_files(),
                    known_workspaces=self.state._state.get("knownWorkspaces") or [],
                )
                if resolved is not None:
                    norm = self.state.record_open(str(resolved), is_external=False)
                    return {
                        "content": [{"type": "text", "text": norm}],
                        "structuredContent": {"resolved": True, "filePath": norm},
                    }
                return {
                    "content": [{"type": "text", "text": "unresolved"}],
                    "structuredContent": {"resolved": False},
                }

            if name == "app_open_clipboard":
                self.state.reload_from_disk()
                clip_data = read_os_clipboard_payload()
                resolved = resolve_dropped_item(
                    drop_data=clip_data,
                    active_file=self.state.get_active_file(),
                    recent_files=self.state.get_recent_files(),
                    known_workspaces=self.state._state.get("knownWorkspaces") or [],
                )
                if resolved is not None:
                    norm = self.state.record_open(str(resolved), is_external=False)
                    return {
                        "content": [{"type": "text", "text": norm}],
                        "structuredContent": {"resolved": True, "filePath": norm},
                    }
                return {
                    "content": [{"type": "text", "text": "unresolved"}],
                    "structuredContent": {
                        "resolved": False,
                        "error": "剪贴板中未检测到可识别的文档链接、文件路径或文件名（可在左侧右键文件点「复制链接」或选中文件名按 Ctrl+C 后再点此按钮）。",
                    },
                }

            if name == "app_upload_dropped_chunk":
                st_res = stage_dropped_blob_chunk(
                    staging_dir=self.state.dropped_dir,
                    upload_id=str(args["upload_id"]),
                    file_name=str(args["file_name"]),
                    chunk_index=int(args["chunk_index"]),
                    total_chunks=int(args["total_chunks"]),
                    chunk_base64=str(args["chunk_base64"]),
                )
                if st_res.get("done") and st_res.get("filePath"):
                    self.state.record_open(st_res["filePath"], is_external=False)
                return {
                    "content": [{"type": "text", "text": "ok"}],
                    "structuredContent": st_res,
                }

            if name == "app_check_external_open":
                info = self.state.get_external_sync_info()
                return {
                    "content": [{"type": "text", "text": "ok"}],
                    "structuredContent": info,
                }

            if name == "app_log_ui_event":
                try:
                    ev = str(args.get("event", ""))[:64]
                    det = str(args.get("detail", ""))[:500]
                    ts = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    with (self.data_dir / "ui_events.log").open("a", encoding="utf-8") as lf:
                        lf.write(f"[{ts}] {ev}: {det}\n")
                except Exception:
                    pass
                return {
                    "content": [{"type": "text", "text": "ok"}],
                    "structuredContent": {"ok": True},
                }

            if name == "app_get_conversation_radar":
                self.state.reload_from_disk()
                max_c = int(args.get("max_conversations", 12))
                convs = scan_conversation_radar(
                    supported_exts=OFFICE_EXTS,
                    classify_fn=classify_office_ext,
                    skip_code_exts=TEXT_CODE_EXTS,
                    extra_transcripts=self.state._state.get("knownTranscripts") or [],
                    max_conversations=max_c,
                )
                return {
                    "content": [{"type": "text", "text": f"conversations={len(convs)}"}],
                    "structuredContent": {"conversations": convs},
                }

            if name == "app_toggle_drop_capsule":
                en = args.get("enable")
                cap_res = launch_or_toggle_capsule(
                    self.data_dir, enable=bool(en) if isinstance(en, bool) else None
                )
                return {
                    "content": [{"type": "text", "text": "ok"}],
                    "structuredContent": cap_res,
                }

            return {
                "isError": True,
                "content": [{"type": "text", "text": f"未知工具：{name}"}],
            }
        except Exception as exc:
            log_err(f"Tool error in {name}: {exc}\n{traceback.format_exc()}")
            return {
                "isError": True,
                "content": [{"type": "text", "text": f"执行失败：{exc}"}],
                "structuredContent": {"error": str(exc)},
            }

    def handle_rpc(self, msg: Dict[str, Any]) -> Optional[Dict[str, Any]]:
        method = msg.get("method", "")
        req_id = msg.get("id")
        params = msg.get("params") or {}
        if req_id is None:
            return None

        try:
            if method == "initialize":
                client_proto = params.get("protocolVersion") or "2025-06-18"
                return {
                    "jsonrpc": "2.0",
                    "id": req_id,
                    "result": {
                        "protocolVersion": client_proto,
                        "capabilities": {
                            "tools": {"listChanged": False},
                            "resources": {"subscribe": False, "listChanged": False},
                        },
                        "serverInfo": {
                            "name": "office-studio",
                            "version": "3.1.1",
                        },
                    },
                }

            if method == "ping":
                return {"jsonrpc": "2.0", "id": req_id, "result": {}}

            if method == "tools/list":
                return {"jsonrpc": "2.0", "id": req_id, "result": {"tools": self.tools}}

            if method == "tools/call":
                res = self.call_tool(params.get("name", ""), params.get("arguments") or {})
                return {"jsonrpc": "2.0", "id": req_id, "result": res}

            if method == "resources/list":
                return {
                    "jsonrpc": "2.0",
                    "id": req_id,
                    "result": {
                        "resources": [
                            {
                                "uri": APP_URI,
                                "name": "Office 本地预览工作台",
                                "description": "Word / Excel / PPT 本地高保真预览、无损快改与 PDF 导出工作台",
                                "mimeType": RESOURCE_MIME_TYPE,
                                "_meta": {"ui": {"prefersBorder": False}},
                            }
                        ]
                    },
                }

            if method == "resources/templates/list":
                return {"jsonrpc": "2.0", "id": req_id, "result": {"resourceTemplates": []}}

            if method == "resources/read":
                uri = params.get("uri", "")
                if uri != APP_URI and not uri.startswith("ui://word-studio/"):
                    return {
                        "jsonrpc": "2.0",
                        "id": req_id,
                        "error": {"code": -32002, "message": f"Resource not found: {uri}"},
                    }
                return {
                    "jsonrpc": "2.0",
                    "id": req_id,
                    "result": {
                        "contents": [
                            {
                                "uri": uri or APP_URI,
                                "mimeType": RESOURCE_MIME_TYPE,
                                "text": self.read_app_html(),
                                "_meta": {"ui": {"prefersBorder": False}},
                            }
                        ]
                    },
                }

            if method == "prompts/list":
                return {"jsonrpc": "2.0", "id": req_id, "result": {"prompts": []}}

            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "error": {"code": -32601, "message": f"Method not found: {method}"},
            }
        except Exception as exc:
            log_err(f"RPC error ({method}): {exc}\n{traceback.format_exc()}")
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "error": {"code": -32603, "message": str(exc)},
            }


def serve_stdio(server: OfficeStudioMcpServer) -> None:
    stdin_buf = sys.stdin.buffer
    stdout_buf = sys.stdout.buffer

    while True:
        first_line = stdin_buf.readline()
        if not first_line:
            break
        stripped = first_line.strip()
        if not stripped:
            continue

        use_content_length = False
        if stripped.lower().startswith(b"content-length:"):
            use_content_length = True
            length = int(stripped.split(b":", 1)[1].strip())
            while True:
                hline = stdin_buf.readline()
                if not hline or hline in (b"\r\n", b"\n"):
                    break
            raw_body = stdin_buf.read(length)
        else:
            raw_body = stripped

        try:
            payload = json.loads(raw_body.decode("utf-8"))
        except Exception as exc:
            log_err(f"Invalid JSON input: {exc}")
            continue

        if isinstance(payload, list):
            responses = [r for item in payload if (r := server.handle_rpc(item)) is not None]
            if not responses:
                continue
            out_bytes = json.dumps(responses, ensure_ascii=False).encode("utf-8")
        else:
            resp = server.handle_rpc(payload)
            if resp is None:
                continue
            out_bytes = json.dumps(resp, ensure_ascii=False).encode("utf-8")

        if use_content_length:
            header = f"Content-Length: {len(out_bytes)}\r\n\r\n".encode("ascii")
            stdout_buf.write(header + out_bytes)
        else:
            stdout_buf.write(out_bytes + b"\n")
        stdout_buf.flush()


def main() -> None:
    parser = argparse.ArgumentParser(description="Office Local Studio MCP Server")
    parser.add_argument("--data-dir", "--data_dir", dest="data_dir", default="")
    parser.add_argument("--html-path", dest="html_path", default="")
    args, _ = parser.parse_known_args()

    plugin_root = Path(__file__).resolve().parent.parent
    data_dir = (
        Path(args.data_dir).expanduser().resolve()
        if args.data_dir
        else default_data_dir()
    )
    html_path = (
        Path(args.html_path).expanduser().resolve()
        if args.html_path
        else (plugin_root / "ui" / "app.html")
    )

    server = OfficeStudioMcpServer(
        plugin_root=plugin_root, data_dir=data_dir, html_path=html_path
    )
    serve_stdio(server)


if __name__ == "__main__":
    main()
