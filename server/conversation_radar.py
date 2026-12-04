#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Conversation File Radar (`conversation_radar.py`).

Automatically indexes previewable local documents, PDFs, slides, spreadsheets,
and datasets referenced across the user's recent interactive Antigravity conversations,
grouping them by conversation so the user can switch to any conversation's files
in 1 click without dragging or hunting through folders.
"""

from __future__ import annotations

import datetime as dt
import json
import os
import re
import time
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Set, Tuple

from drop_resolver import try_parse_single_path

USER_REQ_RE = re.compile(r"<USER_REQUEST>\s*(.*?)\s*</USER_REQUEST>", re.DOTALL)
FILE_URI_SCAN_RE = re.compile(r"""file://[^\s"'<>\]\r\n]+""", re.IGNORECASE)

PRIMARY_EXT_PRIORITY = {
    ".docx": 0,
    ".doc": 0,
    ".wps": 0,
    ".pdf": 1,
    ".pptx": 2,
    ".ppt": 2,
    ".dps": 2,
    ".xlsx": 3,
    ".xlsm": 3,
    ".xls": 3,
    ".csv": 3,
    ".dta": 4,
    ".sav": 4,
    ".parquet": 4,
    ".vsdx": 4,
}

# Key by transcript path and filter set, since custom logs can share the same basename.
_RADAR_CACHE: Dict[tuple, Tuple[int, int, float, Optional[Dict[str, Any]]]] = {}


def _is_internal_or_noise(p: Path) -> bool:
    if p.name.startswith("~$") or p.name.startswith("."):
        return True
    parts = {part.casefold() for part in p.parts}
    if parts.intersection({".system_generated", "plugin_data", "node_modules", "__pycache__"}):
        return True
    if ".gemini" in parts and ("plugins" in parts or "scratch" in parts):
        return True
    return False


def _clean_prompt_title(raw: str) -> str:
    txt = raw.replace("\\n", " ").replace("\\r", " ").replace('\\"', '"')
    txt = re.sub(r"\[Attachment:.*?\]", "", txt)
    txt = re.sub(r"@?\[([^\]]+)\]\(file://[^\s]+\)", r"\1", txt, flags=re.IGNORECASE)
    txt = re.sub(r"\s+", " ", txt).strip()
    if len(txt) > 42:
        return txt[:41] + "…"
    return txt


def _infer_project_badge(files: List[Dict[str, Any]]) -> str:
    """Infer a concise project folder label from the conversation's files."""
    if not files:
        return ""
    p = Path(files[0]["path"]).parent
    parts = [seg for seg in p.parts if seg not in ("\\", "/") and not seg.endswith(":\\") and not seg.endswith(":")]
    generic = {
        "manuscript",
        "submission_package",
        "output",
        "outputs",
        "docs",
        "doc",
        "ppt",
        "paper",
        "papers",
        "data",
        "figures",
        "results",
        "experiments",
    }
    for seg in reversed(parts):
        if seg.lower() not in generic and len(seg) >= 2:
            return seg
    return p.name


def _text_fields(value):
    if isinstance(value, str):
        yield value
    elif isinstance(value, dict):
        for item in value.values():
            yield from _text_fields(item)
    elif isinstance(value, list):
        for item in value:
            yield from _text_fields(item)


def _parse_single_transcript(
    conv_id: str,
    tp: Path,
    supported_exts: Set[str],
    classify_fn: Callable[[Path], str],
    skip_code_exts: Set[str],
) -> Optional[Dict[str, Any]]:
    st = tp.stat()
    size = st.st_size
    if size < 40:
        return None

    with tp.open("rb") as f:
        if size <= 600 * 1024:
            head_text = f.read().decode("utf-8", errors="replace")
            tail_text = ""
        else:
            head_text = f.read(96 * 1024).decode("utf-8", errors="replace")
            f.seek(max(96 * 1024, size - 380 * 1024))
            tail_text = f.read().decode("utf-8", errors="replace")

    # Decode records before looking for paths: JSON escaping applies to both
    # backslashes and some non-ASCII names. Ignore malformed or partial records
    # at the two sample boundaries while keeping their valid neighbours.
    suffixes = "|".join(re.escape(x) for x in sorted(supported_exts, key=len, reverse=True))
    win_paths = re.compile(
        r"""(?<![/\w])[A-Za-z]:[\\/][^\r\n"'<>|?*]*?(?:"""
        + suffixes + r""")(?=$|[\s"'<>|,;，。；)\]}])""", re.IGNORECASE
    )
    prompts = []
    candidates = []
    interactive = False
    for sample in (head_text, tail_text):
        for line in sample.splitlines():
            try:
                item = json.loads(line)
            except (ValueError, RecursionError):
                continue
            if not isinstance(item, dict):
                continue
            content = "\n".join(_text_fields(item.get("content", "")))
            if item.get("source") == "USER_EXPLICIT" or item.get("role") == "user":
                interactive = True
                request = USER_REQ_RE.search(content)
                title = _clean_prompt_title(request.group(1) if request else content)
                if title:
                    prompts.append(title)
            for field in (content, *_text_fields(item.get("tool_calls")), *_text_fields(item.get("media"))):
                matches = [(m.start(), m.group(), True) for m in FILE_URI_SCAN_RE.finditer(field)]
                matches.extend((m.start(), m.group(), False) for m in win_paths.finditer(field))
                candidates.extend((raw, uri) for _, raw, uri in sorted(matches))
    if not interactive:
        return None

    seen_paths = set()
    files_found: List[Dict[str, Any]] = []
    for raw, uri in reversed(candidates):
        try:
            p = try_parse_single_path(raw)
            if uri and p is None:
                # Markdown's closing delimiter follows the URL; literal balanced
                # parentheses inside a filename must survive.
                p = try_parse_single_path(raw.rstrip(").,;，。；"))
            if p is None or p in seen_paths or _is_internal_or_noise(p):
                continue
            ext = p.suffix.lower()
            if ext not in supported_exts or (ext in skip_code_exts and ext not in {".md", ".markdown", ".tex"}):
                continue
            if not uri and ext in {".png", ".jpg", ".jpeg", ".gif", ".svg"}:
                continue
            fst = p.stat()
        except (OSError, ValueError, RuntimeError):
            continue
        seen_paths.add(p)
        norm = str(p)
        files_found.append(
            {
                "path": norm,
                "name": p.name,
                "docKind": classify_fn(p),
                "ext": ext,
                "parentDir": str(p.parent),
                "sizeBytes": fst.st_size,
                "modifiedAt": dt.datetime.fromtimestamp(fst.st_mtime).strftime("%m-%d %H:%M"),
                "_pri": PRIMARY_EXT_PRIORITY.get(ext, 9),
            }
        )
        if len(files_found) >= 24:
            break

    if not files_found:
        return None

    # Sort primary Office/PDF files first while preserving recency within same priority
    files_found.sort(key=lambda item: item["_pri"])
    for item in files_found:
        item.pop("_pri", None)

    proj_badge = _infer_project_badge(files_found)
    first_prompt = prompts[0] if prompts else "历史会话"
    latest_prompt = prompts[-1] if len(prompts) > 1 and prompts[-1] != first_prompt else ""

    return {
        "conversationId": conv_id,
        "title": first_prompt,
        "latestPrompt": latest_prompt,
        "projectBadge": proj_badge,
        "updatedAt": dt.datetime.fromtimestamp(st.st_mtime).strftime("%m-%d %H:%M"),
        "updatedTs": st.st_mtime,
        "fileCount": len(files_found),
        "files": files_found,
    }


def scan_conversation_radar(
    supported_exts: Set[str],
    classify_fn: Callable[[Path], str],
    skip_code_exts: Set[str],
    extra_transcripts: Optional[List[str]] = None,
    max_conversations: int = 12,
) -> List[Dict[str, Any]]:
    transcript_targets: Dict[Path, Tuple[float, str]] = {}
    if max_conversations <= 0:
        return []

    # 1. Standard Antigravity brain directory
    for app_sub in ("antigravity", "antigravity-ide", "antigravity-cli"):
        brain_dir = Path.home() / ".gemini" / app_sub / "brain"
        if not brain_dir.is_dir():
            continue
        try:
            with os.scandir(brain_dir) as it:
                for entry in it:
                    if not entry.is_dir(follow_symlinks=False):
                        continue
                    tp = Path(entry.path) / ".system_generated" / "logs" / "transcript.jsonl"
                    if tp.is_file():
                        try:
                            mt = tp.stat().st_mtime
                            transcript_targets[tp] = (mt, entry.name)
                        except OSError:
                            pass
        except OSError:
            pass

    # 2. Any explicit transcriptPath recorded by hooks
    for raw_tp in extra_transcripts or []:
        try:
            tp = Path(raw_tp).expanduser().resolve()
            if tp.is_file():
                cid = tp.parent.parent.parent.name if ".system_generated" in tp.parts else tp.parent.name
                transcript_targets[tp] = (tp.stat().st_mtime, cid)
        except (OSError, ValueError, RuntimeError, TypeError):
            continue

    ordered = sorted(transcript_targets.items(), key=lambda kv: kv[1][0], reverse=True)[:28]
    results: List[Dict[str, Any]] = []
    seen_file_sets = set()
    active_cache_keys = set()
    for tp, (_, cid) in ordered:
        try:
            st = tp.stat()
            key = (tp, frozenset(supported_exts), frozenset(skip_code_exts))
            active_cache_keys.add(key)
            cached = _RADAR_CACHE.get(key)
            if cached and cached[:2] == (st.st_mtime_ns, st.st_size) and cached[2] > time.monotonic():
                parsed = cached[3]
            else:
                parsed = _parse_single_transcript(cid, tp, supported_exts, classify_fn, skip_code_exts)
                # A linked file may appear or disappear while its transcript is idle.
                _RADAR_CACHE[key] = (st.st_mtime_ns, st.st_size, time.monotonic() + 30, parsed)
            if parsed is not None:
                file_set = frozenset(Path(item["path"]) for item in parsed["files"])
                if file_set not in seen_file_sets:
                    seen_file_sets.add(file_set)
                    results.append(parsed)
                    if len(results) >= max_conversations:
                        break
        except (OSError, ValueError, RuntimeError):
            continue

    for key in _RADAR_CACHE.keys() - active_cache_keys:
        del _RADAR_CACHE[key]
    return results
