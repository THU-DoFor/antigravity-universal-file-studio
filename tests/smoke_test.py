#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Automated Smoke Test Suite for Antigravity Universal File Studio.
Verifies MCP JSON-RPC stdio handshake, single-file UI bundle integrity,
Word lossless Run Surgery, Excel cell editing, SQLite browsing, and Auto-Open hooks.
"""

from __future__ import annotations

import json
import sqlite3
import subprocess
import sys
import tempfile
from pathlib import Path

import docx
import openpyxl


def main() -> None:
    repo_root = Path(__file__).resolve().parent.parent
    server_py = repo_root / "server" / "word_studio_server.py"
    hook_py = repo_root / "hooks" / "office_auto_open_hook.py"

    with tempfile.TemporaryDirectory(prefix="ufs_smoke_") as tmp:
        tmp_p = Path(tmp)
        data_dir = tmp_p / "pdata"

        # 1. Build sample .docx
        docx_p = tmp_p / "test.docx"
        d = docx.Document()
        p = d.add_paragraph()
        r_bold = p.add_run("关键词：")
        r_bold.bold = True
        p.add_run("【待填：研究主题】")
        d.save(str(docx_p))

        # 2. Build sample .xlsx
        xlsx_p = tmp_p / "test.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Metrics"
        ws.append(["Name", "Score"])
        ws.append(["Alpha", 95])
        wb.save(str(xlsx_p))
        wb.close()

        # 3. Build sample .sqlite
        db_p = tmp_p / "test.sqlite"
        conn = sqlite3.connect(str(db_p))
        conn.execute("CREATE TABLE items (id INT, title TEXT)")
        conn.execute("INSERT INTO items VALUES (1, 'Sample')")
        conn.commit()
        conn.close()

        proc = subprocess.Popen(
            [sys.executable, "-u", "-X", "utf8", str(server_py), f"--data_dir={data_dir}"],
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )

        seq = 0

        def rpc(method: str, params: dict | None = None) -> dict:
            nonlocal seq
            seq += 1
            req = {"jsonrpc": "2.0", "id": seq, "method": method}
            if params is not None:
                req["params"] = params
            assert proc.stdin and proc.stdout
            proc.stdin.write((json.dumps(req, ensure_ascii=False) + "\n").encode("utf-8"))
            proc.stdin.flush()
            resp = json.loads(proc.stdout.readline().decode("utf-8"))
            assert "error" not in resp, resp
            res = resp["result"]
            assert not (isinstance(res, dict) and res.get("isError")), res
            return res

        try:
            init = rpc("initialize", {"protocolVersion": "2025-06-18", "capabilities": {}})
            assert init["serverInfo"]["version"] == "2.0.0" or "studio" in init["serverInfo"]["name"]

            ui_res = rpc("resources/read", {"uri": "ui://word-studio/app.html"})
            assert len(ui_res["contents"][0]["text"]) > 500_000

            # Word lossless replace + Undo
            w_upd = rpc(
                "tools/call",
                {
                    "name": "app_batch_replace",
                    "arguments": {
                        "file_path": str(docx_p),
                        "replacements": [{"find": "【待填：研究主题】", "replace": "人机协同治理"}],
                    },
                },
            )["structuredContent"]
            assert w_upd["editResult"]["replacedCount"] == 1
            w_undo = rpc(
                "tools/call", {"name": "app_undo_edit", "arguments": {"file_path": str(docx_p)}}
            )["structuredContent"]
            assert w_undo["stats"]["placeholderCount"] == 1

            # Excel cell edit
            xl_upd = rpc(
                "tools/call",
                {
                    "name": "app_update_excel_cells",
                    "arguments": {
                        "file_path": str(xlsx_p),
                        "sheet_name": "Metrics",
                        "updates": [{"row": 1, "col": 1, "value": "99"}],
                    },
                },
            )["structuredContent"]
            assert xl_upd["sheetData"]["rows"][1][1]["v"] == "99"

            # SQLite inspect
            sq = rpc(
                "tools/call",
                {"name": "app_get_doc_bundle", "arguments": {"file_path": str(db_p)}},
            )["structuredContent"]
            assert "items" in sq["sheetNames"]
        finally:
            proc.terminate()

        # Hook test
        hook_out = subprocess.check_output(
            [sys.executable, "-u", "-X", "utf8", str(hook_py)],
            input=json.dumps({"hookEventName": "Stop", "terminationReason": "NO_TOOL_CALL"}),
            text=True,
            encoding="utf-8",
        )
        assert json.loads(hook_out.strip())["decision"] == "allow"
        print("[PASS] All Universal File Studio smoke tests passed!")


if __name__ == "__main__":
    main()
