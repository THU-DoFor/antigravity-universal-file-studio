#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Cross-Platform Native File Picker & System File Manager Reveal.
- Windows: Win32 `comdlg32.GetOpenFileNameW` attached to `GetForegroundWindow()` + `explorer.exe /select`
- macOS: AppleScript `choose file` + `open -R`
- Linux: `zenity` / `kdialog` / `tkinter.filedialog` + `xdg-open`
"""

from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any, Collection, Dict, Optional

WIN32_PICKER_SCRIPT = r"""
import ctypes, json, os, sys
from ctypes import wintypes

class OPENFILENAMEW(ctypes.Structure):
    _fields_ = [
        ('lStructSize', wintypes.DWORD),
        ('hwndOwner', wintypes.HWND),
        ('hInstance', wintypes.HINSTANCE),
        ('lpstrFilter', wintypes.LPCWSTR),
        ('lpstrCustomFilter', wintypes.LPWSTR),
        ('nMaxCustFilter', wintypes.DWORD),
        ('nFilterIndex', wintypes.DWORD),
        ('lpstrFile', wintypes.LPWSTR),
        ('nMaxFile', wintypes.DWORD),
        ('lpstrFileTitle', wintypes.LPWSTR),
        ('nMaxFileTitle', wintypes.DWORD),
        ('lpstrInitialDir', wintypes.LPCWSTR),
        ('lpstrTitle', wintypes.LPCWSTR),
        ('Flags', wintypes.DWORD),
        ('nFileOffset', wintypes.WORD),
        ('nFileExtension', wintypes.WORD),
        ('lpstrDefExt', wintypes.LPCWSTR),
        ('lCustData', wintypes.LPARAM),
        ('lpfnHook', ctypes.c_void_p),
        ('lpTemplateName', wintypes.LPCWSTR),
        ('pvReserved', ctypes.c_void_p),
        ('dwReserved', wintypes.DWORD),
        ('FlagsEx', wintypes.DWORD),
    ]

try:
    aware = ctypes.windll.shcore.SetProcessDpiAwareness
    aware.argtypes, aware.restype = [ctypes.c_int], ctypes.c_long
    aware(2)
except Exception:
    try:
        aware = ctypes.windll.user32.SetProcessDPIAware
        aware.argtypes, aware.restype = [], wintypes.BOOL
        aware()
    except Exception:
        pass

init_dir = sys.argv[1] if len(sys.argv) > 1 and os.path.isdir(sys.argv[1]) else os.getcwd()
filter_idx = int(sys.argv[2]) if len(sys.argv) > 2 else 1

filters = (
    "所有支持格式 (办公 / 照片图像 / 科研数据 / 电子书 / 压缩包 / 字体)\0"
    "*.docx;*.doc;*.wps;*.rtf;*.odt;*.xlsx;*.xlsm;*.xls;*.et;*.ods;*.csv;*.tsv;*.pptx;*.ppt;*.dps;*.odp;*.vsdx;*.vsd;"
    "*.heic;*.heif;*.avif;*.tif;*.tiff;*.psd;*.bmp;*.ico;*.webp;*.emf;*.wmf;*.eps;*.jpg;*.jpeg;*.png;*.gif;*.svg;"
    "*.dta;*.sav;*.zsav;*.sas7bdat;*.parquet;*.feather;*.arrow;*.sqlite;*.sqlite3;*.db;*.mat;*.npy;*.npz;*.h5;*.hdf5;*.ipynb;"
    "*.epub;*.mobi;*.fb2;*.xps;*.cbz;*.zip;*.7z;*.tar;*.tgz;*.gz;*.eml;*.msg;*.ics;*.vcf;*.ttf;*.otf;*.woff;*.woff2\0"
    "Office 与 WPS 办公文档 (*.docx;*.doc;*.wps;*.xlsx;*.xls;*.et;*.csv;*.pptx;*.ppt;*.dps;*.vsdx)\0"
    "*.docx;*.doc;*.wps;*.rtf;*.odt;*.xlsx;*.xlsm;*.xls;*.et;*.ods;*.csv;*.tsv;*.pptx;*.ppt;*.dps;*.odp;*.vsdx;*.vsd\0"
    "照片、科研大图与设计稿 (*.heic;*.tif;*.tiff;*.psd;*.bmp;*.webp;*.emf;*.eps;*.jpg;*.png;*.svg)\0"
    "*.heic;*.heif;*.avif;*.tif;*.tiff;*.psd;*.bmp;*.ico;*.cur;*.tga;*.dds;*.webp;*.emf;*.wmf;*.eps;*.jpg;*.jpeg;*.png;*.gif;*.svg\0"
    "科研实证数据与数据库 (*.dta;*.sav;*.parquet;*.sqlite;*.db;*.mat;*.npy;*.npz;*.h5;*.ipynb)\0"
    "*.dta;*.sav;*.zsav;*.sas7bdat;*.xpt;*.parquet;*.feather;*.arrow;*.sqlite;*.sqlite3;*.db;*.mat;*.npy;*.npz;*.h5;*.hdf5;*.ipynb\0"
    "电子书、压缩包、邮件与字体 (*.epub;*.mobi;*.zip;*.7z;*.tar;*.eml;*.msg;*.ttf;*.otf)\0"
    "*.epub;*.mobi;*.fb2;*.xps;*.oxps;*.cbz;*.zip;*.7z;*.tar;*.tgz;*.gz;*.bz2;*.xz;*.eml;*.msg;*.ics;*.vcf;*.ttf;*.otf;*.woff;*.woff2\0"
    "所有文件 (*.*)\0*.*\0\0"
)

if len(sys.argv) > 3 and sys.argv[3]:
    title, _, rest = filters.split("\0", 2)
    filters = title + "\0" + sys.argv[3] + "\0" + rest

foreground = ctypes.windll.user32.GetForegroundWindow
foreground.argtypes, foreground.restype = [], wintypes.HWND
open_file = ctypes.windll.comdlg32.GetOpenFileNameW
open_file.argtypes, open_file.restype = [ctypes.POINTER(OPENFILENAMEW)], wintypes.BOOL
buf = ctypes.create_unicode_buffer(32768)
ofn = OPENFILENAMEW()
ofn.lStructSize = ctypes.sizeof(OPENFILENAMEW)
ofn.hwndOwner = foreground()
ofn.lpstrFilter = filters
ofn.nFilterIndex = filter_idx
ofn.lpstrFile = ctypes.cast(buf, wintypes.LPWSTR)
ofn.nMaxFile = len(buf)
ofn.lpstrInitialDir = init_dir
ofn.lpstrTitle = "选择要在全能文件预览工作台中打开的文件"
ofn.Flags = 0x00080000 | 0x00001000 | 0x00000800 | 0x00000008 | 0x00000004

ok = open_file(ctypes.byref(ofn))
if ok and buf.value:
    sys.stdout.write(json.dumps({"cancelled": False, "filePath": buf.value}, ensure_ascii=False))
else:
    extended_error = ctypes.windll.comdlg32.CommDlgExtendedError
    extended_error.argtypes, extended_error.restype = [], wintypes.DWORD
    code = extended_error()
    if code:
        raise OSError(f"Windows 文件选择器错误 0x{code:04x}")
    sys.stdout.write(json.dumps({"cancelled": True}, ensure_ascii=False))
"""


def pick_office_file_native(
    initial_dir: Optional[str] = None, filter_index: int = 1,
    supported_extensions: Collection[str] = (),
) -> Dict[str, Any]:
    start_dir = (
        str(Path(initial_dir).resolve())
        if (initial_dir and Path(initial_dir).is_dir())
        else os.getcwd()
    )

    if os.name == "nt":
        proc = subprocess.run(
            [
                sys.executable,
                "-u",
                "-X",
                "utf8",
                "-c",
                WIN32_PICKER_SCRIPT,
                start_dir,
                str(filter_index),
                ";".join("*" + ext for ext in sorted(supported_extensions)),
            ],
            stdin=subprocess.DEVNULL,
            capture_output=True,
            text=True,
            timeout=300,
            encoding="utf-8",
            errors="replace",
        )
        if proc.returncode != 0:
            raise RuntimeError(f"调起本机资源管理器失败：{proc.stderr.strip()}")
        out = proc.stdout.strip()
        return json.loads(out) if out else {"cancelled": True}

    if sys.platform == "darwin":
        osa = (
            f'POSIX path of (choose file with prompt "选择要预览的本地文件" '
            f'default location (POSIX file "{start_dir}"))'
        )
        proc = subprocess.run(
            ["osascript", "-e", osa],
            stdin=subprocess.DEVNULL,
            capture_output=True,
            text=True,
            timeout=300,
        )
        if proc.returncode == 0 and proc.stdout.strip():
            return {"cancelled": False, "filePath": proc.stdout.strip()}
        return {"cancelled": True}

    # Linux: zenity -> kdialog
    if shutil.which("zenity"):
        proc = subprocess.run(
            ["zenity", "--file-selection", f"--filename={start_dir}/"],
            stdin=subprocess.DEVNULL,
            capture_output=True,
            text=True,
            timeout=300,
        )
        if proc.returncode == 0 and proc.stdout.strip():
            return {"cancelled": False, "filePath": proc.stdout.strip()}
        return {"cancelled": True}

    return {"cancelled": True, "error": "未检测到图形化文件选择器，请使用侧栏目录浏览打开。"}


def reveal_in_windows_explorer(file_path: str) -> Dict[str, Any]:
    p = Path(file_path).expanduser().resolve()
    if not p.exists():
        raise FileNotFoundError(f"文件不存在：{p}")
    if os.name == "nt":
        if p.is_dir():
            subprocess.Popen(["explorer.exe", str(p)])
        else:
            subprocess.Popen(["explorer.exe", f"/select,{p}"])
    elif sys.platform == "darwin":
        subprocess.Popen(["open", "-R", str(p)])
    elif shutil.which("xdg-open"):
        subprocess.Popen(["xdg-open", str(p if p.is_dir() else p.parent)])
    return {"ok": True, "path": str(p)}
