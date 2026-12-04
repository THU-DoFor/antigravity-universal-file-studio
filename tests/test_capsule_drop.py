"""Windows OLE regressions not covered by the host smoke test."""

import json
import os
import struct
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "server"))

from capsule_drop_data import extract_drop_payload_from_idataobject
from drop_resolver import resolve_dropped_item

if os.name == "nt":
    import pythoncom as com
    import win32clipboard
    import win32con
    import winerror
    from win32com.server.exception import COMException
    from win32com.server.policy import DesignatedWrapPolicy
    from win32com.server.util import NewEnum

    class DragSource(DesignatedWrapPolicy):
        _com_interfaces_ = [com.IID_IDataObject]
        _public_methods_ = ["GetData", "EnumFormatEtc"]

        def __init__(self, formats):
            self.formats = formats
            self._wrap_(self)

        def EnumFormatEtc(self, direction):
            formats = [(fmt, None, com.DVASPECT_CONTENT, index, medium)
                       for fmt, index, medium in self.formats]
            return NewEnum(formats, iid=com.IID_IEnumFORMATETC)

        def GetData(self, format_etc):
            fmt, _, _, index, medium = format_etc
            key = fmt, index, medium
            if key not in self.formats:
                raise COMException(scode=winerror.DV_E_FORMATETC)
            contents = self.formats[key]
            if medium == com.TYMED_ISTREAM:
                stream = com.CreateStreamOnHGlobal()
                stream.Write(contents)
                stream.Seek(0, 0)
                contents = stream
            result = com.STGMEDIUM()
            result.set(medium, contents)
            return result


@unittest.skipUnless(os.name == "nt", "Requires Windows OLE")
class CapsuleDropTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        from capsule_win32 import api
        com.OleInitialize()
        cls.addClassCleanup(api.OleUninitialize)

    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.sample = self.root / "中文 sample.txt"
        self.sample.write_bytes(b"sample")

    def resolve(self, formats):
        obj = com.WrapObject(DragSource(formats), com.IID_IDataObject, com.IID_IDataObject)
        payload = extract_drop_payload_from_idataobject(obj, self.root)
        return resolve_dropped_item(payload, None, [], [])

    def test_formats(self):
        uri = self.sample.as_uri()
        cases = [
            ("text/x-moz-url", (uri + "\ntitle").encode("utf-16le")),
            ("UniformResourceLocatorW", uri.encode("utf-16le")),
            ("UniformResourceLocator", uri.encode()),
            ("FileNameW", str(self.sample).encode("utf-16le")),
            ("HTML Format", f'Version:1.0\r\nStartHTML:80\r\n<a href="{uri}">中文</a>'.encode()),
            ("text/html", f'<a href="{uri}">中文</a>'.encode()),
            ("text/uri-list", uri.encode()),
            ("codefiles", json.dumps([str(self.sample)]).encode()),
            ("ResourceURLs", json.dumps([{"uri": uri}]).encode()),
            ("text/plain", str(self.sample).encode()),
            (win32con.CF_UNICODETEXT, str(self.sample).encode("utf-16le")),
            (win32con.CF_TEXT, uri.encode("ascii")),
            ("vendorUri", b"\x01\xff" + uri.encode() + b"\0suffix"),
            ("vendorPath", b"\x03" + str(self.sample).encode("utf-16le") + b"\0\0"),
            ("vendorLarge", b"\0" * (2 * 1024 * 1024 + 1) + uri.encode()),
        ]
        for name, value in cases:
            with self.subTest(name=name):
                fmt = win32clipboard.RegisterClipboardFormat(name) if isinstance(name, str) else name
                self.assertEqual(self.resolve({(fmt, -1, com.TYMED_HGLOBAL): value}), self.sample)

    def test_indexed_virtual_file(self):
        contents = win32clipboard.RegisterClipboardFormat("FileContents")
        group = win32clipboard.RegisterClipboardFormat("FileGroupDescriptorW")
        for name, data in [("virtual.url", f"[InternetShortcut]\nURL={self.sample.as_uri()}".encode()),
                           ("virtual.xlsx", b"sheet" * 300000)]:
            with self.subTest(name=name):
                descriptor = bytearray(596)
                struct.pack_into("<I", descriptor, 0, 1)
                encoded = name.encode("utf-16le")
                descriptor[76:76 + len(encoded)] = encoded
                resolved = self.resolve({(group, -1, com.TYMED_HGLOBAL): bytes(descriptor),
                                         (contents, 0, com.TYMED_ISTREAM): data})
                if name.endswith(".url"):
                    self.assertEqual(resolved, self.sample)
                else:
                    self.assertEqual(resolved.name, name)
                    self.assertEqual(resolved.read_bytes(), data)

    def test_layered_window_and_wrapped_drop_target(self):
        import win32gui
        from floating_drop_capsule import CapsuleWindow
        from studio_state import read_state

        window = CapsuleWindow(self.root, "native-test")
        try:
            window.open()
            style = win32gui.GetWindowLong(window.hwnd, win32con.GWL_EXSTYLE)
            flags = (win32con.WS_EX_LAYERED | win32con.WS_EX_TOPMOST |
                     win32con.WS_EX_TOOLWINDOW | win32con.WS_EX_NOACTIVATE)
            self.assertEqual(style & flags, flags)
            source = DragSource({(win32con.CF_UNICODETEXT, -1, com.TYMED_HGLOBAL):
                                 str(self.sample).encode("utf-16le")})
            obj = com.WrapObject(source, com.IID_IDataObject, com.IID_IDataObject)
            target = window.com_target
            self.assertEqual(target.DragEnter(obj, 0, (0, 0), 1), 1)
            self.assertEqual(target.DragOver(0, (0, 0), 4), 4)
            target.DragLeave()
            self.assertEqual(target.Drop(obj, 0, (0, 0), 2), 0)  # MOVE-only drag
            self.assertEqual(target.Drop(obj, 0, (0, 0), 1), 1)
            self.assertEqual(read_state(self.root)["externalOpenFile"], str(self.sample))

            hit_close = (window.width - 8) | (12 << 16)
            win32gui.SendMessage(window.hwnd, win32con.WM_LBUTTONDOWN, 0, hit_close)
            win32gui.SendMessage(window.hwnd, win32con.WM_LBUTTONUP, 0, hit_close)
            self.assertIsNone(window.hwnd)
        finally:
            window.destroy()
            if window.atom:
                window.api.UnregisterClassW(window.class_name, window.instance)
            win32gui.PumpWaitingMessages()


if __name__ == "__main__":
    unittest.main()
