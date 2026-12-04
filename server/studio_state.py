"""Atomic shared state for the MCP server, lifecycle hooks, and drop capsule."""

from __future__ import annotations

import datetime as dt
import errno
import json
import os
import tempfile
import time
from contextlib import contextmanager
from pathlib import Path

if os.name == "nt":
    import msvcrt
else:
    import fcntl


def default_data_dir() -> Path:
    configured = os.environ.get("PLUGIN_DATA", "").strip()
    if configured:
        return Path(configured).expanduser().resolve()
    host = Path.home() / ".gemini" / "antigravity" / "plugin_data" / "word-studio"
    legacy = Path.home() / ".gemini" / "config" / "plugin_data" / "word-studio"
    return legacy if not host.exists() and legacy.exists() else host


@contextmanager
def file_lock(path: Path, timeout: float = 6.0):
    """Keep the lock inode stable across atomic JSON replacements and process exits."""
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("a+b") as lock:
        deadline = time.monotonic() + timeout
        while True:
            try:
                if os.name == "nt":
                    lock.seek(0)
                    # Windows permits a byte-range lock beyond the end of a file.
                    msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
                else:
                    fcntl.flock(lock.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
                break
            except OSError as exc:
                if exc.errno not in (errno.EACCES, errno.EAGAIN, errno.EDEADLK):
                    raise
                if time.monotonic() >= deadline:
                    raise TimeoutError(f"等待预览台状态锁超时：{path}") from exc
                time.sleep(0.05)
        yield  # Closing the descriptor releases its OS lock, including on exceptions.


def _load_state(data_dir: Path) -> dict:
    try:
        state = json.loads((data_dir / "state.json").read_text(encoding="utf-8-sig"))
    except FileNotFoundError:
        return {"activeFile": None, "recentFiles": [], "undoHistory": {}}
    if not isinstance(state, dict):
        raise ValueError(f"无效的预览台状态：{data_dir / 'state.json'}")
    return state


def read_state(data_dir: Path) -> dict:
    try:
        return _load_state(data_dir)
    except ValueError:
        # Older versions wrote from multiple processes. Preserve a damaged
        # snapshot for recovery; the next writer will archive it under the lock.
        return {}


@contextmanager
def state_transaction(data_dir: Path):
    with file_lock(data_dir / "state.lock"):
        try:
            state = _load_state(data_dir)
        except ValueError:
            os.replace(data_dir / "state.json", data_dir / f"state.invalid-{time.time_ns()}.json")
            state = {}
        before = json.dumps(state, ensure_ascii=False)
        yield state
        after = json.dumps(state, ensure_ascii=False)
        if after == before:
            return
        tmp = None
        try:
            with tempfile.NamedTemporaryFile(
                mode="w", encoding="utf-8", dir=data_dir, prefix=".state-", delete=False
            ) as stream:
                tmp = Path(stream.name)
                stream.write(after)
                stream.flush()
                os.fsync(stream.fileno())
            for attempt in range(6):
                try:
                    os.replace(tmp, data_dir / "state.json")
                    break
                except PermissionError:
                    if attempt == 5:
                        raise
                    time.sleep(0.02 * (attempt + 1))
        finally:
            if tmp:
                tmp.unlink(missing_ok=True)


def external_sequence(state: dict) -> int:
    try:
        return max(0, int(state.get("externalTriggerSeq", 0)))
    except (ValueError, TypeError, OverflowError):
        return 0


def record_file_open(data_dir: Path, path: str | Path, *, is_external: bool = False,
                     only_if_inactive: bool = False, doc_kind: str | None = None) -> dict:
    target = Path(path).expanduser().resolve()
    norm = str(target)
    with state_transaction(data_dir) as state:
        if is_external or not only_if_inactive or not state.get("activeFile"):
            state["activeFile"] = norm
        if is_external:
            state["externalOpenFile"] = norm
            state["externalTriggerSeq"] = external_sequence(state) + 1
        entry = {"path": norm, "name": target.name, "openedAt": dt.datetime.now().isoformat(timespec="seconds")}
        if doc_kind:
            entry["docKind"] = doc_kind
        others = [
            r for r in (state.get("recentFiles") or [])
            if isinstance(r, dict) and r.get("path") and Path(r["path"]) != target
        ]
        state["recentFiles"] = [entry, *others[:19]]
    return state
