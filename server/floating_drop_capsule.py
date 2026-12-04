#!/usr/bin/env python3
"""A single nonactivating, layered Win32 drop target for the preview pane."""

from __future__ import annotations

import argparse
import ctypes as C
import faulthandler
import json
import logging
import os
import subprocess
import sys
import time
import uuid
from ctypes import wintypes as W
from pathlib import Path

from capsule_drop_data import extract_drop_payload_from_idataobject
from drop_resolver import resolve_dropped_item
from studio_state import default_data_dir, file_lock, read_state, record_file_open

LOG = logging.getLogger("capsule")
IDLE_LABEL = "拖入对话文件即可预览"


def get_capsule_status_file(data_dir: Path) -> Path:
    return data_dir / "capsule_status.json"


def _status(data_dir):
    try:
        value = json.loads(get_capsule_status_file(data_dir).read_text(encoding="utf-8"))
        return value if isinstance(value, dict) else {}
    except (OSError, ValueError):
        return {}


def _save_status(data_dir, status):
    path = get_capsule_status_file(data_dir)
    temp = path.with_suffix(f".{os.getpid()}.tmp")
    try:
        temp.write_text(json.dumps(status), encoding="utf-8")
        for attempt in range(5):
            try:
                os.replace(temp, path)
                return
            except PermissionError:
                if attempt == 4:
                    raise
                time.sleep(0.02)
    finally:
        temp.unlink(missing_ok=True)


def _process_stamp(pid):
    """A creation FILETIME identifies a particular live process after PID reuse."""
    from capsule_win32 import api

    if not isinstance(pid, int) or not 0 < pid <= 0xffffffff:
        return None
    handle = api.OpenProcess(0x1000, False, pid)  # PROCESS_QUERY_LIMITED_INFORMATION
    if not handle:
        return None
    try:
        code = W.DWORD()
        if not api.GetExitCodeProcess(handle, C.byref(code)) or code.value != 259:
            return None
        created, ended, kernel, user = (W.FILETIME() for _ in range(4))
        if api.GetProcessTimes(handle, C.byref(created), C.byref(ended),
                               C.byref(kernel), C.byref(user)):
            return created.dwHighDateTime << 32 | created.dwLowDateTime
    finally:
        api.CloseHandle(handle)
    return None


def get_capsule_running_info(data_dir: Path) -> dict:
    info = _status(data_dir)
    if os.name == "nt" and info.get("pid") and not info.get("stopRequested"):
        stamp = _process_stamp(info["pid"])
        created = info.get("created")
        updated = info.get("updatedAt")
        # A legacy status only recorded wall-clock time. A reused PID starts
        # strictly after the previous daemon's last status update.
        matches = stamp == created if created else (
            stamp and isinstance(updated, (float, int)) and stamp / 10_000_000 - 11644473600 <= updated
        )
        if stamp and matches:
            return {key: info.get(key) for key in ("pid", "x", "y")} | {"running": True}
    return {"running": False, "pid": 0}


def _toggle_under_lock(data_dir, enable):
    current = get_capsule_running_info(data_dir)
    target_on = not current["running"] if enable is None else bool(enable)
    if target_on == current["running"]:
        return current

    # Only the daemon writes its ready/position status. An independent stop
    # marker cannot be erased by a concurrent mouse-up position save.
    if not target_on:
        info = _status(data_dir)
        token = info.get("token")
        if isinstance(token, str) and len(token) == 32 and all(c in "0123456789abcdef" for c in token):
            (data_dir / f".capsule-{token}.stop").touch()
        else:  # Existing daemon launched by the previous plugin version.
            _save_status(data_dir, {**info, "stopRequested": True})
        stamp = info.get("created") or _process_stamp(current["pid"])
        deadline = time.monotonic() + 4
        while time.monotonic() < deadline and stamp and _process_stamp(current["pid"]) == stamp:
            time.sleep(0.05)
        if stamp and _process_stamp(current["pid"]) == stamp:
            return {**current, "error": "悬浮窗尚未响应关闭请求。"}
        return {"running": False, "pid": 0}

    token = uuid.uuid4().hex
    pyw = Path(sys.executable).with_name("pythonw.exe")
    proc = subprocess.Popen(
        [str(pyw if pyw.is_file() else sys.executable), "-X", "utf8", str(Path(__file__).resolve()),
         "--run-daemon", "--data-dir", str(data_dir), "--token", token],
        stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
        creationflags=subprocess.CREATE_NO_WINDOW,
    )
    deadline = time.monotonic() + 6
    while time.monotonic() < deadline and proc.poll() is None:
        info = _status(data_dir)
        if info.get("token") == token and info.get("pid") == proc.pid:
            return get_capsule_running_info(data_dir)
        time.sleep(0.05)
    if proc.poll() is None:
        (data_dir / f".capsule-{token}.stop").touch()
    return {"running": False, "pid": 0, "error": f"悬浮窗启动失败，请查看 {data_dir / 'capsule.log'}"}


def launch_or_toggle_capsule(data_dir: Path, enable: bool | None = None) -> dict:
    if os.name != "nt":
        return {"running": False, "error": "桌面拖拽悬浮窗仅适用于 Windows。"}
    try:
        with file_lock(data_dir / "capsule-control.lock", timeout=12):
            return _toggle_under_lock(data_dir, enable)
    except OSError as exc:
        return {**get_capsule_running_info(data_dir), "error": str(exc)}


def write_dropped_file_to_plugin_state(data_dir: Path, resolved_path: Path) -> None:
    record_file_open(data_dir, resolved_path, is_external=True)


def _drop_target(window):
    import pythoncom
    from win32com.server.policy import DesignatedWrapPolicy

    class CapsuleDropTarget(DesignatedWrapPolicy):
        _public_methods_ = ["DragEnter", "DragOver", "DragLeave", "Drop"]
        _com_interfaces_ = [pythoncom.IID_IDropTarget]

        def __init__(self):
            self._wrap_(self)

        @staticmethod
        def effect(allowed):
            # A preview never transfers ownership of a source file (DROPEFFECT_MOVE).
            return (allowed & 1) or (allowed & 4)

        def DragEnter(self, data_obj, key_state, point, effect):
            try:
                accepted = self.effect(effect)
                if accepted:
                    window.draw("hover", "松开即可预览")
                return accepted
            except BaseException:
                LOG.exception("DragEnter")
                return 0

        def DragOver(self, key_state, point, effect):
            try:
                return self.effect(effect)
            except BaseException:
                LOG.exception("DragOver")
                return 0

        def DragLeave(self):
            try:
                window.draw("idle", IDLE_LABEL)
            except BaseException:
                LOG.exception("DragLeave")

        def Drop(self, data_obj, key_state, point, effect):
            try:
                accepted = self.effect(effect)
                if accepted and window.receive(extract_drop_payload_from_idataobject(data_obj, window.data_dir)):
                    return accepted
                return 0
            except BaseException:
                LOG.exception("Drop")
                return 0

    return CapsuleDropTarget()


class CapsuleWindow:
    def __init__(self, data_dir, token):
        import win32con
        from capsule_win32 import api, WNDPROC

        self.api = api
        self.msg = win32con
        self.data_dir = data_dir
        self.token = token
        self.created = _process_stamp(os.getpid())
        self.stop_file = data_dir / f".capsule-{token}.stop"
        self.instance = api.GetModuleHandleW(None)
        self.class_name = "AntigravityFilePreviewCapsule"
        self.hwnd = None
        self.registered = self.atom = False
        self.callback = WNDPROC(self.dispatch)
        self.drop_policy = self.com_target = None
        self.drag_offset = None
        self.close_pressed = False
        self.mode, self.label = "idle", IDLE_LABEL
        self.idle_at = 0
        self.set_dpi(96)
        saved = _status(data_dir)
        x = saved.get("x")
        y = saved.get("y")
        self.x, self.y = self.clamp(x if isinstance(x, int) else api.GetSystemMetrics(0) - self.width - 48,
                                    y if isinstance(y, int) else 80)

    def set_dpi(self, dpi):
        self.width = round(222 * dpi / 96)
        self.height = round(40 * dpi / 96)

    def clamp(self, x, y):
        api, msg = self.api, self.msg
        left, top = api.GetSystemMetrics(msg.SM_XVIRTUALSCREEN), api.GetSystemMetrics(msg.SM_YVIRTUALSCREEN)
        right = left + api.GetSystemMetrics(msg.SM_CXVIRTUALSCREEN) - self.width
        bottom = top + api.GetSystemMetrics(msg.SM_CYVIRTUALSCREEN) - self.height
        return max(left, min(x, right)), max(top, min(y, bottom))

    def move(self, x, y):
        from capsule_win32 import checked

        self.x, self.y = self.clamp(x, y)
        flags = self.msg.SWP_NOSIZE | self.msg.SWP_NOACTIVATE | self.msg.SWP_NOZORDER
        checked(self.api.SetWindowPos(self.hwnd, None, self.x, self.y, 0, 0, flags))

    def draw(self, mode, label):
        from capsule_win32 import blit, render_pill

        pixels = render_pill(self.width, self.height, mode, label)
        blit(self.hwnd, self.x, self.y, self.width, self.height, pixels)
        self.mode, self.label = mode, label
        self.idle_at = time.monotonic() + 2 if mode in ("ok", "error") else 0

    def receive(self, payload):
        state = read_state(self.data_dir)
        path = resolve_dropped_item(payload, state.get("activeFile"), state.get("recentFiles") or [],
                                    state.get("knownWorkspaces") or [])
        if path is None or not path.is_file():
            self.draw("error", "未找到对应的本地文件")
            LOG.info("Unresolved drop. Formats %s", list(payload.get("mimeData", {})))
            return False
        write_dropped_file_to_plugin_state(self.data_dir, path)
        self.draw("ok", path.name)
        return True

    def save_status(self, stopped=False):
        _save_status(self.data_dir, {"pid": 0 if stopped else os.getpid(), "token": self.token,
                                     "created": self.created, "x": self.x, "y": self.y,
                                     "stopRequested": stopped, "updatedAt": time.time()})

    def should_stop(self):
        return self.stop_file.exists()

    def open(self):
        import pythoncom
        from capsule_win32 import WNDCLASSEXW, checked

        api, msg = self.api, self.msg
        wc = WNDCLASSEXW()
        wc.cbSize = C.sizeof(wc)
        wc.lpfnWndProc = self.callback
        wc.hInstance = self.instance
        wc.lpszClassName = self.class_name
        wc.hCursor = checked(api.LoadCursorW(None, 32512))  # IDC_ARROW
        self.atom = checked(api.RegisterClassExW(C.byref(wc)))
        style = msg.WS_EX_LAYERED | msg.WS_EX_TOPMOST | msg.WS_EX_TOOLWINDOW | msg.WS_EX_NOACTIVATE
        self.hwnd = checked(api.CreateWindowExW(style, self.class_name, "全能文件预览 · 拖拽悬浮窗",
                                                msg.WS_POPUP, self.x, self.y, self.width, self.height,
                                                None, None, self.instance, None))
        if hasattr(api, "GetDpiForWindow"):
            self.set_dpi(api.GetDpiForWindow(self.hwnd) or 96)
        self.x, self.y = self.clamp(self.x, self.y)
        self.draw("idle", IDLE_LABEL)
        self.drop_policy = _drop_target(self)
        iid = pythoncom.IID_IDropTarget
        self.com_target = pythoncom.WrapObject(self.drop_policy, iid, iid)
        pythoncom.RegisterDragDrop(self.hwnd, self.com_target)
        self.registered = True
        api.DragAcceptFiles(self.hwnd, True)
        checked(api.SetTimer(self.hwnd, 1, 200, None))
        api.ShowWindow(self.hwnd, msg.SW_SHOWNOACTIVATE)
        self.save_status()

    def destroy(self):
        import pythoncom

        if self.hwnd:
            if self.registered:
                try:
                    pythoncom.RevokeDragDrop(self.hwnd)
                except pythoncom.com_error:
                    LOG.exception("RevokeDragDrop")
                finally:
                    self.registered = False
            self.api.DragAcceptFiles(self.hwnd, False)
            self.api.KillTimer(self.hwnd, 1)
            self.api.DestroyWindow(self.hwnd)

    def run(self):
        import win32gui

        try:
            if self.should_stop():
                return
            self.open()
            win32gui.PumpMessages()
        finally:
            try:
                self.destroy()
            finally:
                self.com_target = self.drop_policy = None
                if self.atom:
                    self.api.UnregisterClassW(self.class_name, self.instance)
                self.save_status(stopped=True)
                self.stop_file.unlink(missing_ok=True)

    def handle_message(self, hwnd, message, wparam, lparam):
        from capsule_win32 import checked

        api, msg = self.api, self.msg
        if message == msg.WM_DESTROY:
            self.hwnd = None
            api.PostQuitMessage(0)
            return 0
        if not self.hwnd:
            # CreateWindowExW dispatches messages before it returns the HWND.
            return api.DefWindowProcW(hwnd, message, wparam, lparam)
        if message == msg.WM_MOUSEACTIVATE:
            return msg.MA_NOACTIVATE
        if message == msg.WM_CLOSE:
            self.destroy()
        elif message == msg.WM_TIMER:
            if self.should_stop():
                self.destroy()
            elif self.idle_at and time.monotonic() >= self.idle_at:
                self.draw("idle", IDLE_LABEL)
        elif message == msg.WM_LBUTTONDOWN:
            self.close_pressed = C.c_short(lparam & 0xffff).value >= self.width - self.height * 3 // 4
            api.SetCapture(hwnd)
            if not self.close_pressed:
                pt = W.POINT()
                checked(api.GetCursorPos(C.byref(pt)))
                self.drag_offset = pt.x - self.x, pt.y - self.y
        elif message == msg.WM_MOUSEMOVE and self.drag_offset:
            pt = W.POINT()
            checked(api.GetCursorPos(C.byref(pt)))
            self.move(pt.x - self.drag_offset[0], pt.y - self.drag_offset[1])
        elif message == msg.WM_LBUTTONUP:
            x, y = C.c_short(lparam & 0xffff).value, C.c_short((lparam >> 16) & 0xffff).value
            close = self.close_pressed and self.width - self.height * 3 // 4 <= x < self.width and 0 <= y < self.height
            api.ReleaseCapture()
            if close:
                self.destroy()
        elif message == msg.WM_CAPTURECHANGED:
            if self.drag_offset:
                self.save_status()
            self.drag_offset = None
            self.close_pressed = False
        elif message == msg.WM_DISPLAYCHANGE:
            self.move(self.x, self.y)
        elif message == 0x02E0:  # WM_DPICHANGED
            self.set_dpi((wparam & 0xffff) or 96)
            rect = C.cast(lparam, C.POINTER(W.RECT)).contents
            self.x, self.y = self.clamp(rect.left, rect.top)
            self.draw(self.mode, self.label)
        elif message == msg.WM_DROPFILES:
            try:
                length = api.DragQueryFileW(wparam, 0, None, 0)
                if length:
                    filename = C.create_unicode_buffer(length + 1)
                    api.DragQueryFileW(wparam, 0, filename, length + 1)
                    self.receive({"filePath": filename.value})
            finally:
                api.DragFinish(wparam)
        else:
            return api.DefWindowProcW(hwnd, message, wparam, lparam)
        return 0

    def dispatch(self, hwnd, message, wparam, lparam):
        try:
            return self.handle_message(hwnd, message, wparam, lparam)
        except BaseException:
            LOG.exception("Window message %#x", message)
            return 0


def run_capsule_daemon(data_dir: Path, token: str | None = None) -> None:
    data_dir.mkdir(parents=True, exist_ok=True)
    with (data_dir / "capsule.log").open("a", encoding="utf-8", buffering=1) as log:
        old_stdout, old_stderr = sys.stdout, sys.stderr
        sys.stdout = sys.stderr = log
        handler = logging.StreamHandler(log)
        handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
        LOG.addHandler(handler)
        LOG.setLevel(logging.INFO)
        faulthandler.enable(log)
        try:
            import pythoncom
            from capsule_win32 import api

            if not hasattr(api, "SetProcessDpiAwarenessContext") or not api.SetProcessDpiAwarenessContext(-4):
                api.SetProcessDPIAware()
            pythoncom.OleInitialize()
            try:
                with file_lock(data_dir / "capsule-instance.lock", timeout=0):
                    CapsuleWindow(data_dir, token or uuid.uuid4().hex).run()
            finally:
                api.OleUninitialize()
        except BaseException:
            LOG.exception("Capsule daemon failed")
            raise
        finally:
            faulthandler.disable()
            LOG.removeHandler(handler)
            sys.stdout, sys.stderr = old_stdout, old_stderr


def main():
    parser = argparse.ArgumentParser(description="Floating OLE drop capsule")
    parser.add_argument("--run-daemon", action="store_true")
    parser.add_argument("--data-dir", type=Path, default=default_data_dir())
    parser.add_argument("--token", type=lambda value: uuid.UUID(value).hex)
    args = parser.parse_args()
    if args.run_daemon:
        run_capsule_daemon(args.data_dir.resolve(), args.token)
    else:
        print(json.dumps(launch_or_toggle_capsule(args.data_dir.resolve(), enable=True), ensure_ascii=False))


if __name__ == "__main__":
    main()
