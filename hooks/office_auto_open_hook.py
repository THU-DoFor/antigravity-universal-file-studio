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

import json
import os
import re
import sys
import time
from pathlib import Path
from typing import Any, Dict, List, Optional

PLUGIN_ROOT = Path(__file__).resolve().parent.parent
SERVER_DIR = PLUGIN_ROOT / "server"
if str(SERVER_DIR) not in sys.path:
    sys.path.insert(0, str(SERVER_DIR))

from drop_resolver import resolve_dropped_item, try_parse_single_path
from studio_state import default_data_dir, read_state, record_file_open, state_transaction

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


def record_known_workspaces(payload: Dict[str, Any], data_dir: Path) -> None:
    ws_list: List[str] = []
    if payload.get("cwd"):
        ws_list.append(str(payload["cwd"]))
    for w in payload.get("workspacePaths") or []:
        if w:
            ws_list.append(str(w))
    norm_ws: List[str] = []
    for w in ws_list:
        try:
            rp = Path(w).expanduser().resolve()
            if rp.is_dir() and str(rp) not in norm_ws:
                norm_ws.append(str(rp))
        except Exception:
            pass
    tp_raw = str(payload.get("transcriptPath") or "").strip()
    norm_tp = ""
    if tp_raw:
        try:
            tp_obj = Path(tp_raw).expanduser().resolve()
            if tp_obj.is_file():
                norm_tp = str(tp_obj)
        except Exception:
            pass

    if not norm_ws and not norm_tp:
        return

    with state_transaction(data_dir) as state:
        if norm_ws:
            existing = state.get("knownWorkspaces") or []
            state["knownWorkspaces"] = (norm_ws + [x for x in existing if x not in norm_ws])[:15]
        if norm_tp:
            existing = state.get("knownTranscripts") or []
            state["knownTranscripts"] = ([norm_tp] + [x for x in existing if x != norm_tp])[:20]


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
        record_file_open(data_dir, candidate, only_if_inactive=True)
        now = time.time()
        with state_transaction(data_dir) as state:
            pending = {
                k: v for k, v in state.get("pendingAutoOpens", {}).items()
                if now - v.get("detectedAt", 0) <= 240
            }
            pending[str(payload.get("conversationId", ""))] = {
                "filePath": str(candidate), "detectedAt": now,
            }
            state["pendingAutoOpens"] = pending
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

    conv_id = str(payload.get("conversationId", ""))
    if not (data_dir / "state.json").exists():
        return {"decision": "allow"}
    with state_transaction(data_dir) as state:
        pending = state.get("pendingAutoOpens", {}).pop(conv_id, None)
    if not pending:
        return {"decision": "allow"}

    age = time.time() - float(pending.get("detectedAt", 0))
    fp = Path(pending.get("filePath", ""))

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


def trigger_explicit_preview_switch(file_path: Path, data_dir: Optional[Path] = None) -> None:
    record_file_open(data_dir or default_data_dir(), file_path, is_external=True)


def handle_pre_invocation(payload: Dict[str, Any], data_dir: Path) -> Dict[str, Any]:
    """
    Instant Chat-Input File Switcher:
    When the user drags a file pill from Chat Canvas into the bottom-left Chat Input box
    and sends e.g. `预览 @xxx.docx`, `打开 @xxx.pdf`, `/open xxx`, or just `@xxx.docx` alone,
    immediately switch the right-hand preview pane in <0.5s BEFORE the LLM even starts!
    """
    raw = str(payload.get("lastUserInput") or "").strip()
    if not raw or len(raw) > 32767 or "\n" in raw:
        return {}
    command = re.match(r"^(?:用预览台打开|打开预览|预览|查看|打开)\s*|^/open\s+", raw, re.IGNORECASE)
    expr = raw[command.end():].strip() if command else raw
    expr = expr.removeprefix("@").strip()
    link = re.fullmatch(r"\[[^\]]*\]\((file://.+)\)", expr, re.IGNORECASE)
    if link:
        expr = link.group(1)
    elif len(expr) >= 2 and (expr[0], expr[-1]) in {('"', '"'), ("'", "'"), ("“", "”"), ("`", "`")}:
        expr = expr[1:-1].strip()

    if not expr:
        return {}
    direct = try_parse_single_path(expr)
    if direct is None:
        # An absolute link refers to a particular file. A missing target must
        # never silently open another file with the same basename.
        if link or expr.lower().startswith("file:") or Path(expr).is_absolute():
            return {}
        if not re.fullmatch(r'[^<>:"|?*\x00-\x1f]+\.[a-zA-Z0-9]{1,12}', expr):
            return {}
        # Embedded mentions and prose around a command are not single file arguments.
        if "@" in expr or re.search(r"\.[A-Za-z0-9]{1,12}\s+\S+", expr):
            return {}

    try:
        st = read_state(data_dir)
        ws_roots = list(st.get("knownWorkspaces") or [])
        if payload.get("cwd") and str(payload["cwd"]) not in ws_roots:
            ws_roots.insert(0, str(payload["cwd"]))
        for w in payload.get("workspacePaths") or []:
            if w and str(w) not in ws_roots:
                ws_roots.insert(0, str(w))

        resolved = direct
        if resolved is None:
            # Prefer an exact current-workspace match before searching ancestors of recents.
            for root in [payload.get("cwd"), *ws_roots]:
                if root and (Path(root) / expr).is_file():
                    resolved = (Path(root) / expr).resolve()
                    break
        if resolved is None:
            if Path(expr).name != expr or (
                not command and not raw.startswith(("@", '"', "'", "“", "`"))
                and (re.search(r"\s", expr) or re.match(r"请|帮我|修改|改写|润色|翻译|总结|检查|生成", expr))
            ):
                return {}
            resolved = resolve_dropped_item(
                drop_data={"fileName": expr},
                active_file=st.get("activeFile"),
                recent_files=st.get("recentFiles") or [],
                known_workspaces=ws_roots,
            )
        if resolved is not None and resolved.is_file():
            trigger_explicit_preview_switch(resolved, data_dir)
            return {
                "injectSteps": [
                    {
                        "systemMessage": {
                            "systemMessage": (
                                f"全能预览台前置钩子已将右侧预览面板即时切换至：{resolved}。"
                                f"请直接调用一次 open_word_studio(file_path={json.dumps(str(resolved), ensure_ascii=False)}) "
                                f"确保面板处于打开状态，并用一句话简短确认已打开该文件即可。"
                            )
                        }
                    }
                ]
            }
    except Exception:
        pass
    return {}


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
        data_dir = default_data_dir()
        record_known_workspaces(payload, data_dir)

        if event_name == "PreInvocation":
            out = handle_pre_invocation(payload, data_dir)
        elif event_name == "PostToolUse":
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
