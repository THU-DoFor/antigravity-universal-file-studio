"""Regressions for inter-process preview requests and conversation switching."""

import json
import multiprocessing
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / "server"), str(ROOT / "hooks")]

import conversation_radar as radar
import office_auto_open_hook as hook
from studio_state import read_state, record_file_open


def write_concurrently(start, data, path, external):
    start.wait(10)
    for _ in range(15):
        record_file_open(data, path, is_external=external)


class SharedStateTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.data = self.root / "data"
        self.a = self.root / "报告 (v.2).txt"
        self.b = self.root / "B.txt"
        for path in (self.a, self.b):
            path.write_text("test", encoding="utf-8")

    def test_independent_writers_increment_once_per_trigger(self):
        ctx = multiprocessing.get_context("spawn")
        start = ctx.Event()
        hook.record_known_workspaces({"cwd": self.root}, self.data)
        writers = [
            ctx.Process(target=write_concurrently, args=(start, self.data, self.b if i else self.a, bool(i)))
            for i in range(4)
        ]
        for proc in writers:
            proc.start()
        try:
            start.set()
            for proc in writers:
                proc.join(20)
                self.assertEqual(proc.exitcode, 0)
        finally:
            for proc in writers:
                if proc.is_alive():
                    proc.terminate()
                proc.join()
        state = read_state(self.data)
        self.assertEqual(state["externalTriggerSeq"], 45)
        self.assertEqual(state["externalOpenFile"], str(self.b))
        self.assertEqual({item["path"] for item in state["recentFiles"]}, {str(self.a), str(self.b)})
        self.assertIn(str(self.root), state["knownWorkspaces"])

    def test_drop_during_host_open_keeps_sequence_and_target_paired(self):
        import word_studio_server as ws
        srv = ws.OfficeStudioMcpServer(ROOT, self.data, ROOT / "ui" / "app.html")

        def during_scan(**_):
            record_file_open(self.data, self.b, is_external=True)
            return []

        with patch.object(ws, "discover_office_files", side_effect=during_scan):
            host = srv.call_tool("open_word_studio", {"file_path": str(self.a)})["structuredContent"]
        self.assertEqual((host["openRequestSeq"], host["externalOpenFile"]), (1, str(self.a)))
        with patch.object(ws, "discover_office_files", return_value=[]):
            bundle = srv.call_tool("app_get_doc_bundle", {"file_path": str(self.a)})["structuredContent"]
        self.assertIsNone(bundle["openRequestSeq"])
        self.assertEqual((bundle["externalSeq"], bundle["externalOpenFile"]), (2, str(self.b)))
        with patch.object(ws, "peek_clipboard_file_fast", return_value=None):
            poll = srv.call_tool("app_check_external_open", {})["structuredContent"]
            self.assertEqual((poll["activeFile"], poll["externalOpenFile"]), (str(self.a), str(self.b)))
            self.b.unlink()
            self.assertIsNone(srv.state.get_external_sync_info()["externalOpenFile"])

    def test_damaged_legacy_state_is_preserved_on_recovery(self):
        self.data.mkdir()
        (self.data / "state.json").write_bytes(b'{"activeFile":')
        record_file_open(self.data, self.a, is_external=True)
        self.assertEqual(read_state(self.data)["externalTriggerSeq"], 1)
        self.assertEqual(next(self.data.glob("state.invalid-*.json")).read_bytes(), b'{"activeFile":')

    def test_hook_accepts_single_target_and_leaves_editing_prompts_alone(self):
        for command in (
            f'打开"{self.a}"', f'@{self.a.name}', f'/open "{self.a.name}"',
            f'预览 @[{self.a.name}]({self.a.as_uri()})',
        ):
            result = hook.handle_pre_invocation({"cwd": str(self.root), "lastUserInput": command}, self.data)
            self.assertIn("injectSteps", result, command)
        for command in (
            f"请修改 @{self.a.name} 的摘要", f"比较 {self.a} 和 {self.b}",
            f"预览 @[{self.a.name}]({self.a.as_uri()}) 然后翻译",
        ):
            result = hook.handle_pre_invocation({"cwd": str(self.root), "lastUserInput": command}, self.data)
            self.assertEqual(result, {}, command)
        self.assertEqual(read_state(self.data)["externalTriggerSeq"], 4)

    def test_radar_decodes_jsonl_and_deduplicates_newest_conversation(self):
        logs = []
        for idx in range(2):
            tp = self.root / f"chat-{idx}" / "transcript.jsonl"
            tp.parent.mkdir()
            lines = [
                json.dumps({"source": "USER_EXPLICIT", "content": "<USER_REQUEST>稿件评审</USER_REQUEST>"}),
                "incomplete {",
                json.dumps({"source": "USER_EXPLICIT", "content": f"预览 @[{self.a.name}]({self.a.as_uri()})"}),
            ]
            tp.write_text("\n".join(lines), encoding="utf-8")
            logs.append(str(tp))
        with patch.object(Path, "home", return_value=self.root):
            result = radar.scan_conversation_radar({".txt"}, lambda p: "inspector", set(), logs)
        self.assertEqual(len(result), 1)
        self.assertEqual(result[0]["title"], "稿件评审")
        self.assertEqual(result[0]["latestPrompt"], f"预览 {self.a.name}")
        self.assertEqual(result[0]["files"][0]["path"], str(self.a))

    def test_pdf_export_preserves_source_and_custom_destination(self):
        import fitz
        from PIL import Image
        from word_studio_server import export_office_to_pdf
        pdf = self.root / "original.pdf"
        with fitz.open() as doc:
            doc.new_page()
            doc.set_metadata({"title": "Original metadata"})
            doc.save(pdf)
        original = pdf.read_bytes()
        self.assertEqual(export_office_to_pdf(str(pdf))["pageCount"], 1)
        copy = self.root / "copy.pdf"
        export_office_to_pdf(str(pdf), str(copy))
        self.assertEqual(copy.read_bytes(), original)
        png = self.root / "original.png"
        Image.new("RGB", (8, 8), "red").save(png)
        export_office_to_pdf(str(png), str(copy))
        self.assertEqual(pdf.read_bytes(), original)
        self.assertNotEqual(copy.read_bytes(), original)


if __name__ == "__main__":
    unittest.main()
