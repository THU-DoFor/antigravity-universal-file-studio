"""Windows ABI and per-pixel-alpha raster surface for the floating capsule."""

import ctypes as C
import os
from ctypes import wintypes as W
from functools import lru_cache
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

P = C.POINTER
LRESULT = C.c_ssize_t
UINT_PTR = C.c_size_t
WNDPROC = C.WINFUNCTYPE(LRESULT, W.HWND, W.UINT, W.WPARAM, W.LPARAM)


class WNDCLASSEXW(C.Structure):
    _fields_ = [
        ("cbSize", W.UINT), ("style", W.UINT), ("lpfnWndProc", WNDPROC),
        ("cbClsExtra", C.c_int), ("cbWndExtra", C.c_int), ("hInstance", W.HINSTANCE),
        ("hIcon", W.HICON), ("hCursor", W.HANDLE), ("hbrBackground", W.HBRUSH),
        ("lpszMenuName", W.LPCWSTR), ("lpszClassName", W.LPCWSTR), ("hIconSm", W.HICON),
    ]


class BITMAPINFOHEADER(C.Structure):
    _fields_ = [
        ("biSize", W.DWORD), ("biWidth", W.LONG), ("biHeight", W.LONG),
        ("biPlanes", W.WORD), ("biBitCount", W.WORD), ("biCompression", W.DWORD),
        ("biSizeImage", W.DWORD), ("biXPelsPerMeter", W.LONG), ("biYPelsPerMeter", W.LONG),
        ("biClrUsed", W.DWORD), ("biClrImportant", W.DWORD),
    ]


class BITMAPINFO(C.Structure):
    _fields_ = [("bmiHeader", BITMAPINFOHEADER), ("bmiColors", W.DWORD * 1)]


class BLENDFUNCTION(C.Structure):
    _fields_ = [(name, C.c_ubyte) for name in
                ("BlendOp", "BlendFlags", "SourceConstantAlpha", "AlphaFormat")]


class WinAPI:
    def __init__(self):
        kernel = C.WinDLL("kernel32", use_last_error=True)
        user = C.WinDLL("user32", use_last_error=True)
        gdi = C.WinDLL("gdi32", use_last_error=True)
        shell = C.WinDLL("shell32", use_last_error=True)
        ole = C.WinDLL("ole32", use_last_error=True)

        def bind(dll, name, result, *args):
            proc = getattr(dll, name)
            proc.argtypes, proc.restype = args, result
            setattr(self, name, proc)

        bind(kernel, "GetModuleHandleW", W.HMODULE, W.LPCWSTR)
        bind(kernel, "GlobalSize", UINT_PTR, W.HGLOBAL)
        bind(kernel, "GlobalLock", C.c_void_p, W.HGLOBAL)
        bind(kernel, "GlobalUnlock", W.BOOL, W.HGLOBAL)
        bind(kernel, "OpenProcess", W.HANDLE, W.DWORD, W.BOOL, W.DWORD)
        bind(kernel, "CloseHandle", W.BOOL, W.HANDLE)
        bind(kernel, "GetExitCodeProcess", W.BOOL, W.HANDLE, P(W.DWORD))
        bind(kernel, "GetProcessTimes", W.BOOL, W.HANDLE, *([P(W.FILETIME)] * 4))
        bind(ole, "OleUninitialize", None)
        bind(user, "RegisterClassExW", W.ATOM, P(WNDCLASSEXW))
        bind(user, "UnregisterClassW", W.BOOL, W.LPCWSTR, W.HINSTANCE)
        bind(user, "CreateWindowExW", W.HWND, W.DWORD, W.LPCWSTR, W.LPCWSTR, W.DWORD,
             C.c_int, C.c_int, C.c_int, C.c_int, W.HWND, W.HMENU, W.HINSTANCE, C.c_void_p)
        bind(user, "DefWindowProcW", LRESULT, W.HWND, W.UINT, W.WPARAM, W.LPARAM)
        bind(user, "DestroyWindow", W.BOOL, W.HWND)
        bind(user, "ShowWindow", W.BOOL, W.HWND, C.c_int)
        bind(user, "SetWindowPos", W.BOOL, W.HWND, W.HWND, C.c_int, C.c_int,
             C.c_int, C.c_int, W.UINT)
        bind(user, "LoadCursorW", W.HANDLE, W.HINSTANCE, C.c_void_p)
        bind(user, "GetSystemMetrics", C.c_int, C.c_int)
        bind(user, "GetCursorPos", W.BOOL, P(W.POINT))
        bind(user, "SetCapture", W.HWND, W.HWND)
        bind(user, "ReleaseCapture", W.BOOL)
        bind(user, "PostQuitMessage", None, C.c_int)
        bind(user, "SetTimer", UINT_PTR, W.HWND, UINT_PTR, W.UINT, C.c_void_p)
        bind(user, "KillTimer", W.BOOL, W.HWND, UINT_PTR)
        bind(user, "GetDC", W.HDC, W.HWND)
        bind(user, "ReleaseDC", C.c_int, W.HWND, W.HDC)
        bind(user, "UpdateLayeredWindow", W.BOOL, W.HWND, W.HDC, P(W.POINT),
             P(W.SIZE), W.HDC, P(W.POINT), W.DWORD, P(BLENDFUNCTION), W.DWORD)
        bind(user, "SetProcessDPIAware", W.BOOL)
        if hasattr(user, "SetProcessDpiAwarenessContext"):
            bind(user, "SetProcessDpiAwarenessContext", W.BOOL, W.HANDLE)
            bind(user, "GetDpiForWindow", W.UINT, W.HWND)
        bind(gdi, "CreateCompatibleDC", W.HDC, W.HDC)
        bind(gdi, "CreateDIBSection", W.HBITMAP, W.HDC, P(BITMAPINFO), W.UINT,
             P(C.c_void_p), W.HANDLE, W.DWORD)
        bind(gdi, "SelectObject", W.HGDIOBJ, W.HDC, W.HGDIOBJ)
        bind(gdi, "DeleteObject", W.BOOL, W.HGDIOBJ)
        bind(gdi, "DeleteDC", W.BOOL, W.HDC)
        bind(shell, "DragAcceptFiles", None, W.HWND, W.BOOL)
        bind(shell, "DragQueryFileW", W.UINT, W.HANDLE, W.UINT, W.LPWSTR, W.UINT)
        bind(shell, "DragFinish", None, W.HANDLE)


api = WinAPI()


def checked(value):
    if not value:
        raise C.WinError(C.get_last_error())
    return value


@lru_cache(maxsize=8)
def _label_font(size):
    fonts = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    for name in ("msyhbd.ttc", "msyh.ttc", "seguiemj.ttf", "segoeui.ttf"):
        try:
            return ImageFont.truetype(str(fonts / name), size)
        except OSError:
            continue
    return ImageFont.load_default()


_COLORS = {
    "idle": ("#183d60", "#739dc0", "#b7d9f1"),
    "hover": ("#145946", "#5bd8a2", "#baffd8"),
    "ok": ("#135948", "#58ba9d", "#baffdf"),
    "error": ("#783230", "#dc8b83", "#ffddd7"),
}


def render_pill(width, height, mode, label):
    # Supersample the outline, lettering and icon at the current monitor DPI.
    scale = height * 3 / 40
    w, h = width * 3, height * 3
    unit = lambda n: max(1, round(n * scale))
    image = Image.new("RGBA", (w, h))
    draw = ImageDraw.Draw(image)
    fill, edge, accent = _COLORS[mode]
    draw.rounded_rectangle((unit(1), unit(1), w - unit(1), h - unit(1)),
                           radius=h // 2, fill=fill, outline=edge, width=unit(1))

    for y in (-5, 0, 5):
        for x in (15, 20):
            cx, cy, r = unit(x), h // 2 + round(y * scale), unit(1)
            draw.ellipse((cx-r, cy-r, cx+r, cy+r), fill=accent)
    close_x, mid_y = w - unit(17), h // 2
    for dy in (-1, 1):
        draw.line((close_x-unit(4), mid_y-dy*unit(4), close_x+unit(4), mid_y+dy*unit(4)),
                  fill=accent, width=unit(1.5))
    font = _label_font(unit(13))
    left, right = unit(32), w - unit(35)
    label = label[:260]
    if draw.textlength(label, font=font) > right - left:
        while label and draw.textlength(label + "…", font=font) > right - left:
            label = label[:-1]
        label += "…"
    draw.text(((left+right)//2, mid_y), label, font=font, anchor="mm", fill="white")
    image = image.resize((width, height), Image.Resampling.LANCZOS)
    return image.tobytes("raw", "BGRa")  # lowercase a = premultiplied, top-down rows


def blit(hwnd, x, y, width, height, pixels):
    screen = checked(api.GetDC(None))
    memory = bitmap = old = None
    try:
        memory = checked(api.CreateCompatibleDC(screen))
        info = BITMAPINFO()
        info.bmiHeader = BITMAPINFOHEADER(C.sizeof(BITMAPINFOHEADER), width, -height, 1, 32)
        bits = C.c_void_p()
        bitmap = checked(api.CreateDIBSection(memory, C.byref(info), 0, C.byref(bits), None, 0))
        C.memmove(bits, pixels, len(pixels))
        old = checked(api.SelectObject(memory, bitmap))
        destination, origin = W.POINT(x, y), W.POINT(0, 0)
        size, blend = W.SIZE(width, height), BLENDFUNCTION(0, 0, 255, 1)
        checked(api.UpdateLayeredWindow(hwnd, screen, C.byref(destination), C.byref(size),
                                       memory, C.byref(origin), 0, C.byref(blend), 0x02))  # ULW_ALPHA
    finally:
        if old:
            api.SelectObject(memory, old)
        if bitmap:
            api.DeleteObject(bitmap)
        if memory:
            api.DeleteDC(memory)
        api.ReleaseDC(None, screen)
