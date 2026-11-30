#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Lifecycle Hook for Office Local Studio (`PostToolUse` + `Stop`).

Automatically detects newly generated or modified Office files (.docx, .doc, .xlsx,
.xlsm, .xls, .pptx, .ppt) during a conversation turn and ensures `open_word_studio`
is invoked before the turn finishes so the right-hand `Office 预览器` side pane
opens automatically without the user having to click links or copy file paths.
"""

from __future__ import annotations

import datetime as dt
import json
import os
import sys
import time
from pathlib import Path
from typing import Any, Dict, List, Optional

# Formats not natively rendered by Antigravity's built-in File View -> auto-open in Studio!
AUTO_OPEN_EXTS = {
    ".docx", ".doc", ".wps", ".rtf", ".odt",
    ".xlsx", ".xlsm", ".xls", ".et", ".ods",
    ".pptx", ".ppt", ".dps", ".odp", ".vsdx", ".vsd",
    ".heic", ".heif", ".avif", ".tif", ".tiff", ".psd", ".bmp", ".ico", ".emf", ".wmf", ".eps",
    ".dta", ".sav", ".zsav", ".sas7bdat", ".parquet", ".feather", ".arrow",
    ".sqlite", ".sqlite3", ".db", ".mat", ".npy", ".npz", ".h5", ".hdf5",
    ".epub", ".mobi", ".fb2", ".xps", ".cbz",
    ".7z", ".msg", ".eml", ".ttf", ".otf",
}
SKIP_DIRS = {
    ".git",
    "node_modules",
    "__pycache__",
    ".venv",
    "venv",
    ".gemini",
    "backups",
    "ppt_cache",
    "legacy_conv_cache",
    "scratch",
}


def get_data_dir() -> Path:
    env_dir = os.environ.get("PLUGIN_DATA", "").strip()
    if env_dir:
        p = Path(env_dir).expanduser().resolve()
    else:
        p = Path.home() / ".gemini" / "config" / "plugin_data" / "word-studio"
    p.mkdir(parents=True, exist_ok=True)
    return p


def scan_recent_office_file(roots: List[str], max_age_sec: float = 25.0) -> Optional[Path]:
    now = time.time()
    best_mtime = 0.0
    best_path: Optional[Path] = None

    seen = set()
    for r in roots:
        if not r:
            continue
        try:
            rp = Path(r).expanduser().resolve()
            if not rp.is_dir() or str(rp) in seen:
                continue
            seen.add(str(rp))
        except Exception:
            continue

        queue = [(rp, 0)]
        visited = 0
        while queue and visited < 250:
            cur, depth = queue.pop(0)
            visited += 1
            try:
                with os.scandir(cur) as it:
                    for entry in it:
                        name = entry.name
                        if name.startswith("~$") or name.startswith("."):
                            continue
                        if entry.is_dir(follow_symlinks=False):
                            if depth < 3 and name not in SKIP_DIRS:
                                queue.append((Path(entry.path), depth + 1))
                        elif entry.is_file(follow_symlinks=False):
                            ext = Path(name).suffix.lower()
                            if ext in AUTO_OPEN_EXTS:
                                st = entry.stat()
                                if (now - st.st_mtime) <= max_age_sec and st.st_mtime > best_mtime:
                                    best_mtime = st.st_mtime
                                    best_path = Path(entry.path).resolve()
            except OSError:
                continue
    return best_path


def update_plugin_active_file(data_dir: Path, file_path: Path) -> None:
    state_file = data_dir / "state.json"
    state: Dict[str, Any] = {"activeFile": None, "recentFiles": [], "undoHistory": {}}
    if state_file.is_file():
        try:
            state = json.loads(state_file.read_text(encoding="utf-8"))
        except Exception:
            pass
    norm = str(file_path)
    state["activeFile"] = norm
    recents = [r for r in state.get("recentFiles", []) if r.get("path") != norm]
    recents.insert(
        0,
        {
            "path": norm,
            "name": file_path.name,
            "openedAt": dt.datetime.now().isoformat(timespec="seconds"),
        },
    )
    state["recentFiles"] = recents[:20]
    tmp = state_file.with_suffix(".hook.tmp")
    tmp.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(tmp, state_file)


def handle_post_tool_use(payload: Dict[str, Any], data_dir: Path) -> Dict[str, Any]:
    if payload.get("error"):
        return {}

    tc = payload.get("toolCall") or {}
    args = tc.get("args") or {}
    candidate: Optional[Path] = None

    # Direct write_file target check
    direct_p = args.get("Path") or args.get("file_path") or ""
    if direct_p:
        try:
            p = Path(direct_p).expanduser().resolve()
            if p.is_file() and p.suffix.lower() in AUTO_OPEN_EXTS and "scratch" not in p.parts:
                candidate = p
        except Exception:
            pass

    # Workspace scan for scripts executed via run_command
    if candidate is None:
        roots = []
        if payload.get("cwd"):
            roots.append(payload["cwd"])
        roots.extend(payload.get("workspacePaths") or [])
        candidate = scan_recent_office_file(roots, max_age_sec=22.0)

    if candidate is not None:
        update_plugin_active_file(data_dir, candidate)
        pending_file = data_dir / "pending_auto_open.json"
        pending_data = {
            "conversationId": payload.get("conversationId", ""),
            "filePath": str(candidate),
            "fileName": candidate.name,
            "detectedAt": time.time(),
        }
        pending_file.write_text(
            json.dumps(pending_data, ensure_ascii=False), encoding="utf-8"
        )
    return {}


def was_preview_opened_recently(transcript_path_str: str, file_name: str) -> bool:
    if not transcript_path_str:
        return False
    tp = Path(transcript_path_str)
    if not tp.is_file():
        return False
    try:
        size = tp.stat().st_size
        with tp.open("rb") as f:
            if size > 24576:
                f.seek(size - 24576)
            tail = f.read().decode("utf-8", errors="replace")
        return "open_word_studio" in tail and file_name in tail
    except Exception:
        return False


def handle_stop(payload: Dict[str, Any], data_dir: Path) -> Dict[str, Any]:
    # Never trigger more than once per user turn or on non-normal stop reasons
    if payload.get("continuationActive") or payload.get("terminationReason") != "NO_TOOL_CALL":
        return {"decision": "allow"}

    pending_file = data_dir / "pending_auto_open.json"
    if not pending_file.is_file():
        return {"decision": "allow"}

    try:
        pending = json.loads(pending_file.read_text(encoding="utf-8"))
    except Exception:
        pending_file.unlink(missing_ok=True)
        return {"decision": "allow"}

    conv_id = payload.get("conversationId", "")
    if pending.get("conversationId") != conv_id:
        return {"decision": "allow"}

    age = time.time() - float(pending.get("detectedAt", 0))
    fp = Path(pending.get("filePath", ""))
    pending_file.unlink(missing_ok=True)

    if age > 240 or not fp.is_file():
        return {"decision": "allow"}

    if was_preview_opened_recently(payload.get("transcriptPath", ""), fp.name):
        return {"decision": "allow"}

    return {
        "decision": "continue",
        "reason": (
            f"检测到本轮刚刚生成或更新了本地 Office 文件：{fp}，尚未在右侧预览面板打开。"
            f"请立即调用 word-studio 服务的 open_word_studio(file_path={json.dumps(str(fp), ensure_ascii=False)}) "
            f"自动在右侧辅助面板「Office 预览器」中展示该文档，随后简短告知用户预览已自动打开。"
        ),
    }


def main() -> None:
    if hasattr(sys.stdin, "reconfigure"):
        sys.stdin.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", newline="\n")

    event_name = ""
    try:
        raw = sys.stdin.read().strip()
        payload = json.loads(raw) if raw else {}
        event_name = payload.get("hookEventName", "")
        data_dir = get_data_dir()

        if event_name == "PostToolUse":
            out = handle_post_tool_use(payload, data_dir)
        elif event_name == "Stop":
            out = handle_stop(payload, data_dir)
        else:
            out = {}
    except Exception:
        out = {"decision": "allow"} if event_name == "Stop" else {}

    sys.stdout.write(json.dumps(out, ensure_ascii=False) + "\n")
    sys.stdout.flush()


if __name__ == "__main__":
    main()
