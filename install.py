#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
One-Click Cross-Platform Installer for Antigravity Universal File Studio (v3.0.0)

Usage:
    python install.py              # Full install (recommended: installs dependencies + deploys plugin)
    python install.py --minimal    # Core dependencies only (Word/Excel/PPT/PDF/Images)
    python install.py --no-deps    # Skip pip install; copy plugin & pin current Python interpreter
"""

from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
from pathlib import Path

PLUGIN_DIR_NAME = "word-studio"
COPY_ITEMS = [
    "plugin.json",
    "README.md",
    "LICENSE",
    "assets",
    "hooks",
    "rules",
    "server",
    "skills",
    "ui",
]


def main() -> None:
    if sys.version_info < (3, 10):
        print(f"[ERROR] Python 3.10+ is required (current: {sys.version.split()[0]}).")
        sys.exit(1)

    parser = argparse.ArgumentParser(description="Install Antigravity Universal File Studio plugin")
    parser.add_argument("--minimal", action="store_true", help="Install minimal core dependencies only")
    parser.add_argument("--no-deps", action="store_true", help="Skip pip install step")
    parser.add_argument(
        "--target-dir",
        default="",
        help="Custom Antigravity plugins root (default: ~/.gemini/config/plugins/word-studio)",
    )
    args = parser.parse_args()

    repo_root = Path(__file__).resolve().parent
    py_exe = str(Path(sys.executable).resolve())
    py_posix = py_exe.replace("\\", "/")

    print("=" * 68)
    print("  Antigravity Universal File Studio v3.0.0 — One-Click Installer")
    print("=" * 68)
    print(f"• Python Interpreter : {py_exe} (v{sys.version.split()[0]})")

    if not args.no_deps:
        req_file = repo_root / ("requirements-minimal.txt" if args.minimal else "requirements.txt")
        print(f"• Installing packages: {req_file.name} ...")
        subprocess.check_call([py_exe, "-m", "pip", "install", "-r", str(req_file)])

    target_dir = (
        Path(args.target_dir).expanduser().resolve()
        if args.target_dir
        else (Path.home() / ".gemini" / "config" / "plugins" / PLUGIN_DIR_NAME)
    )
    target_dir.mkdir(parents=True, exist_ok=True)
    print(f"• Deploying plugin to: {target_dir}")

    for item in COPY_ITEMS:
        src = repo_root / item
        dst = target_dir / item
        if not src.exists():
            continue
        if src.is_dir():
            if dst.exists():
                shutil.rmtree(dst)
            shutil.copytree(
                src,
                dst,
                ignore=shutil.ignore_patterns("__pycache__", "*.pyc", ".DS_Store"),
            )
        else:
            shutil.copy2(src, dst)

    # Pin exact Python interpreter in mcp_config.json & hooks.json so GUI-launched
    # Antigravity never hits PATH mismatches with conda/venv/homebrew environments!
    mcp_cfg = {
        "mcpServers": {
            "word-studio": {
                "command": py_posix,
                "args": [
                    "-u",
                    "-X",
                    "utf8",
                    "${PLUGIN_ROOT}/server/word_studio_server.py",
                    "--data_dir=${PLUGIN_DATA}",
                ],
            }
        }
    }
    (target_dir / "mcp_config.json").write_text(
        json.dumps(mcp_cfg, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )

    hook_cmd = (
        f'"{py_exe}" -u -X utf8 hooks\\office_auto_open_hook.py'
        if os.name == "nt"
        else f'"{py_posix}" -u -X utf8 hooks/office_auto_open_hook.py'
    )
    hooks_cfg = {
        "office-auto-preview": {
            "enabled": True,
            "PostToolUse": [
                {
                    "matcher": "write_file|run_command",
                    "hooks": [{"type": "command", "command": hook_cmd, "timeout": 10}],
                }
            ],
            "Stop": [{"type": "command", "command": hook_cmd, "timeout": 10}],
        }
    }
    (target_dir / "hooks.json").write_text(
        json.dumps(hooks_cfg, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )

    soffice_hint = (
        shutil.which("soffice")
        or Path(r"C:\Program Files\LibreOffice\program\soffice.com").is_file()
        or Path("/Applications/LibreOffice.app/Contents/MacOS/soffice").is_file()
    )
    print("\n[SUCCESS] Plugin installed and configured!")
    if not soffice_hint:
        print(
            "[TIP] Optional: Install LibreOffice (https://www.libreoffice.org/) to enable "
            "high-fidelity PPT/Visio/Legacy .doc rendering and 1-click Office->PDF export."
        )
    print("• Open Antigravity -> Right Auxiliary Pane (+) -> Plugins -> 「全能文件预览」")
    print("• Or Left Sidebar -> Plugins -> 「全能预览工作台」")


if __name__ == "__main__":
    main()
