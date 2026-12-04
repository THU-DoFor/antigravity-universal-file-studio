"""Read Explorer, browser and editor IDataObject formats on the OLE apartment."""

from __future__ import annotations

import ctypes as C
import re
import struct
import tempfile
from pathlib import Path

from drop_resolver import extract_candidate_strings, try_parse_single_path

_PATH_BYTES = re.compile(rb"file://|[a-z]:[\\/]|f\0i\0l\0e\0:\0/\0/\0|[a-z]\0:\0[\\/]\0", re.I)


def _decode(raw: bytes, wide: bool = False) -> str:
    if wide or raw.startswith(b"\xff\xfe") or len(raw) >= 4 and raw[1:4:2] == b"\0\0":
        return raw.decode("utf-16le", "ignore").lstrip("\ufeff").split("\0", 1)[0].strip()
    raw = raw.split(b"\0", 1)[0]
    try:
        return raw.decode("utf-8-sig").strip()
    except UnicodeDecodeError:
        return raw.decode("mbcs", "replace").strip()


def _hdrop_paths(raw: bytes) -> list[str]:
    if len(raw) < 20:
        return []
    offset, _, _, _, wide = struct.unpack_from("<IiiII", raw)
    if not 20 <= offset < len(raw):
        return []
    names = raw[offset:].decode("utf-16le" if wide else "mbcs", "ignore")
    return [name for name in names.split("\0") if name]


def _read_medium(data_obj, fmt, tymed, index=-1):
    import pythoncom

    try:
        return data_obj.GetData((fmt, None, pythoncom.DVASPECT_CONTENT, index, tymed))
    except (pythoncom.com_error, OSError, ValueError):
        return None


def _text_block(data_obj, fmt, index=-1, scan_paths=False):
    import pythoncom
    from capsule_win32 import api

    medium = _read_medium(data_obj, fmt, pythoncom.TYMED_HGLOBAL, index)
    if medium is None:
        return b""
    # .data copies the entire allocation. A custom format can advertise a bitmap.
    handle = getattr(medium, "data_handle", None)
    size = api.GlobalSize(handle) if handle else 0
    if size <= 2 * 1024 * 1024:
        return medium.data or b""
    addr = api.GlobalLock(handle)
    if not addr:
        return b""
    try:
        if not scan_paths:
            return C.string_at(addr, 2 * 1024 * 1024)
        # Retain only a path-length window, even for multi-megabyte editor metadata.
        step = 256 * 1024
        for offset in range(0, size, step):
            chunk = C.string_at(addr + offset, min(size - offset, step + 16))
            match = _PATH_BYTES.search(chunk)
            if match:
                start = offset + match.start()
                return C.string_at(addr + start, min(size - start, 128 * 1024))
        return b""
    finally:
        api.GlobalUnlock(handle)


def _virtual_file(data_obj, descriptor, data_dir, payload):
    """FILEGROUPDESCRIPTORW describes the indexed FileContents IStreams."""
    import pythoncom
    import win32clipboard

    if len(descriptor) < 596:
        return
    count = min(struct.unpack_from("<I", descriptor)[0], (len(descriptor) - 4) // 592)
    contents = win32clipboard.RegisterClipboardFormat("FileContents")
    for index in range(count):
        offset = 4 + 592 * index
        attributes = struct.unpack_from("<I", descriptor, offset + 36)[0]
        if attributes & 0x10:  # FILE_ATTRIBUTE_DIRECTORY
            continue
        name = Path(_decode(descriptor[offset + 72:offset + 592], wide=True)).name
        name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name).rstrip(". ")
        if not name or Path(name).is_reserved():
            continue
        payload.setdefault("fileName", name)
        medium = _read_medium(data_obj, contents, pythoncom.TYMED_ISTREAM, index)
        if medium is None:
            continue
        stream = medium.data
        if name.lower().endswith(".url"):
            data = stream.Read(65536)
            match = re.search(r"(?im)^URL\s*=\s*(file://[^\r\n]+)", _decode(data))
            if match:
                payload["mimeData"]["text/uri-list"] = match[1].strip()
                return
        elif data_dir:
            root = Path(data_dir) / "dropped_files"
            root.mkdir(parents=True, exist_ok=True)
            folder = Path(tempfile.mkdtemp(prefix="ole_", dir=root))
            target = folder / name
            try:
                with target.open("xb") as output:
                    while chunk := stream.Read(1024 * 1024):
                        output.write(chunk)
                payload["filePath"] = str(target)
            except BaseException:
                target.unlink(missing_ok=True)
                folder.rmdir()
                raise
            return


def extract_drop_payload_from_idataobject(data_obj, data_dir: Path | None = None) -> dict:
    import pythoncom
    import win32clipboard
    import win32con

    register = win32clipboard.RegisterClipboardFormat
    mime = {}
    payload = {"mimeData": mime, "filePath": ""}
    try:
        offered = list(data_obj.EnumFormatEtc(pythoncom.DATADIR_GET))
    except (AttributeError, NotImplementedError, pythoncom.com_error, OSError, TypeError):
        offered = []
    globals_offered = {fmt for fmt, _, _, _, flags in offered if flags & pythoncom.TYMED_HGLOBAL}
    if not offered or win32con.CF_HDROP in globals_offered:
        names = _hdrop_paths(_text_block(data_obj, win32con.CF_HDROP))
        if names:
            payload["filePath"] = names[0]
            mime["text/uri-list"] = "\n".join(names)
            return payload

    formats = [
        (register("text/x-moz-url"), "text/x-moz-url", True),
        (register("UniformResourceLocatorW"), "UniformResourceLocatorW", True),
        (register("UniformResourceLocator"), "UniformResourceLocator", False),
        (register("FileNameW"), "FileNameW", True),
        (register("HTML Format"), "HTML Format", False),
        *((register(name), name, False) for name in
          ("ResourceURLs", "codefiles", "text/uri-list", "text/html", "text/plain")),
        (win32con.CF_UNICODETEXT, "CF_UNICODETEXT", True),
        (win32con.CF_TEXT, "CF_TEXT", False),
    ]
    for fmt, key, wide in formats:
        if offered and fmt not in globals_offered:
            continue
        raw = _text_block(data_obj, fmt, scan_paths=True)
        value = _decode(raw, wide) if raw else ""
        if not value:
            continue
        if key == "text/x-moz-url":
            value = value.splitlines()[0].strip()
        elif key == "HTML Format" and value.lower().startswith("version:"):
            start = value.find("<")
            if start >= 0:
                value = value[start:]
        elif key == "FileNameW":
            payload["filePath"] = value
        mime[key] = value
        candidates = extract_candidate_strings({"mimeData": {key: value}})
        if any(try_parse_single_path(item) for item in candidates):
            return payload

    descriptor_fmt = register("FileGroupDescriptorW")
    if not offered or descriptor_fmt in globals_offered:
        descriptor = _text_block(data_obj, descriptor_fmt)
        if descriptor:
            _virtual_file(data_obj, descriptor, data_dir, payload)
            if payload["filePath"] or mime.get("text/uri-list", "").startswith("file://"):
                return payload

    known = {win32con.CF_HDROP, descriptor_fmt, register("FileContents")}
    known.update(fmt for fmt, _, _ in formats)
    for fmt, _, _, index, tymed in offered:
        if fmt in known or not tymed & pythoncom.TYMED_HGLOBAL:
            continue
        raw = _text_block(data_obj, fmt, index, scan_paths=True)
        marker = _PATH_BYTES.search(raw)
        if marker:
            # The string may follow an unaligned binary header.
            body = raw[marker.start():]
            if b"\0" in marker[0]:
                text = body.decode("utf-16le", "ignore")
                mime[f"format-{fmt}"] = text.replace("\0", "\n")
            else:
                for encoding in ("utf-8", "mbcs"):
                    text = body.decode(encoding, "replace").replace("\0", "\n")
                    if text not in mime.values():
                        mime[f"format-{fmt}-{encoding}"] = text
    return payload
