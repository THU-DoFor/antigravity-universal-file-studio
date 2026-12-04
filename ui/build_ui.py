#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Single-file HTML bundler for Office Local Studio MCP App (`ui/app.html`).
"""

from __future__ import annotations

import re
from pathlib import Path


def safe_inline_js(code: str) -> str:
    return re.sub(r"</(script)", r"<\/\1", code, flags=re.IGNORECASE)


def safe_inline_css(css: str) -> str:
    return re.sub(r"</(style)", r"<\/\1", css, flags=re.IGNORECASE)


def convert_ext_apps_esm_to_global(esm_code: str) -> str:
    m = re.search(r"export\s*\{([^}]+)\}\s*;?\s*$", esm_code)
    if not m:
        raise RuntimeError("Could not find trailing export{...} in app-with-deps.js")

    pairs = []
    for raw_item in m.group(1).split(","):
        item = raw_item.strip()
        if not item:
            continue
        if " as " in item:
            local_name, exported_name = [x.strip() for x in item.split(" as ", 1)]
        else:
            local_name = exported_name = item
        pairs.append(f"{exported_name}: {local_name}")

    replacement = "window.__McpExtApps = {" + ", ".join(pairs) + "};\n"
    return esm_code[: m.start()] + replacement


def main() -> None:
    ui_dir = Path(__file__).resolve().parent
    vendor_dir = ui_dir / "vendor"

    css_code = safe_inline_css((ui_dir / "styles.css").read_text(encoding="utf-8"))
    jszip_code = safe_inline_js((vendor_dir / "jszip.min.js").read_text(encoding="utf-8"))
    docx_preview_code = safe_inline_js(
        (vendor_dir / "docx-preview.min.js").read_text(encoding="utf-8")
    )
    ext_apps_raw = (vendor_dir / "app-with-deps.js").read_text(encoding="utf-8")
    ext_apps_code = safe_inline_js(convert_ext_apps_esm_to_global(ext_apps_raw))
    app_logic_code = safe_inline_js(
        (ui_dir / "app_logic.js").read_text(encoding="utf-8")
    )

    html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>全能本地文件预览工作台</title>
  <style>
{css_code}
  </style>
</head>
<body data-paper="white" class="ws-quickedit-enabled">
  <div id="ws-root">
    <!-- Top Primary Action Bar -->
    <header class="ws-topbar" aria-label="预览工具">
      <div class="ws-topbar-group ws-openers" role="group" aria-label="打开与切换文件">
        <button id="ws-native-open-btn" class="ws-btn ws-btn-primary" data-icon="📂" aria-label="选择本机文件" title="选择本机文件"><span>选文件</span></button>
        <button id="ws-radar-btn" class="ws-btn" data-icon="💬" aria-label="会话雷达" aria-controls="ws-drawer" aria-expanded="false" title="会话雷达 · 浏览各历史会话中的文件"><span>会话</span></button>
        <button id="ws-capsule-btn" class="ws-btn" data-icon="🧲" aria-label="悬浮拖拽窗" aria-pressed="false" title="悬浮窗 · 将会话中的文件拖到悬浮窗即可预览"><span>悬浮窗</span></button>
        <button id="ws-paste-open-btn" class="ws-btn" data-icon="📋" aria-label="粘贴打开" title="打开已复制的文件、链接或路径（Ctrl+V）"><span>粘贴</span></button>
        <button id="ws-clip-suggest-btn" class="ws-btn ws-clip-suggest hidden" data-icon="✨" title="打开刚复制的文件"><span id="ws-clip-name"></span></button>
        <button id="ws-file-btn" class="ws-file-pill" aria-controls="ws-drawer" aria-expanded="false" title="切换工作区或最近打开的文档">
          <span id="ws-cur-kind-icon" aria-hidden="true">📄</span>
          <span id="ws-cur-filename" class="ws-file-name">工作区文档</span>
          <span class="ws-file-caret" aria-hidden="true">▾</span>
        </button>
        <button id="ws-reveal-btn" class="ws-btn" data-icon="📁" disabled aria-label="在资源管理器中定位" title="在资源管理器中定位当前文件"></button>
      </div>
      <div class="ws-topbar-group ws-actions" role="group" aria-label="当前文档操作">
        <button id="ws-upgrade-btn" class="ws-btn ws-btn-amber" data-icon="✨" style="display:none"><span></span></button>
        <button id="ws-outline-btn" class="ws-btn" data-icon="📑" aria-controls="ws-drawer" aria-expanded="false" aria-label="章节大纲" title="章节大纲与全文检索"><span>大纲</span></button>
        <button id="ws-ph-btn" class="ws-btn" data-icon="🔍" aria-controls="ws-drawer" aria-expanded="false" aria-label="查找替换" title="查找替换与待填项"><span>替换</span></button>
        <button id="ws-quickedit-toggle" class="ws-btn active" data-icon="✏️" aria-label="双击快改" aria-pressed="true" title="双击段落或单元格进行快改"><span>快改</span></button>
        <button id="ws-undo-btn" class="ws-btn" data-icon="↩" disabled aria-label="撤销上一次修改" title="撤销上一次修改"></button>
        <button id="ws-reload-btn" class="ws-btn" data-icon="🔄" disabled aria-label="重新加载" title="从磁盘重新加载"></button>
        <button id="ws-attach-ctx-btn" class="ws-btn" data-icon="📎" style="display:none" aria-label="引用至对话" title="将当前文档引用至对话"><span>引用</span></button>
        <button id="ws-export-pdf-btn" class="ws-btn" data-icon="📕" disabled aria-label="导出 PDF" title="导出 PDF"><span>PDF</span></button>
      </div>
    </header>

    <!-- Sub-bar: Format-Aware HUD & Zoom Controls -->
    <div class="ws-subbar">
      <button id="ws-stats-pill" class="ws-stats-pill" type="button" disabled>
        <span>📊 支持 Word / Excel / PPT 全格式本地预览与无损快改</span>
      </button>

      <div id="ws-word-zoom-group" class="ws-zoom-bar">
        <button id="ws-paper-btn" class="ws-btn" style="padding:3px 7px;font-size:11.5px" title="切换纸张底色">📄 白纸</button>
        <button id="ws-zoom-out" class="ws-btn ws-btn-icon" style="padding:3px 7px" title="缩小视图">−</button>
        <select id="ws-zoom-select" class="ws-zoom-select" title="页面缩放比例">
          <option value="fit">适应宽度</option>
          <option value="0.6">60%</option>
          <option value="0.75">75%</option>
          <option value="0.9">90%</option>
          <option value="1">100% (1:1)</option>
          <option value="1.15">115%</option>
          <option value="1.3">130%</option>
          <option value="1.5">150%</option>
        </select>
        <button id="ws-zoom-in" class="ws-btn ws-btn-icon" style="padding:3px 7px" title="放大视图">+</button>
      </div>
    </div>

    <!-- Same-Folder Sibling Quick Switcher Bar -->
    <div id="ws-sibling-bar" class="ws-sibling-bar hidden"></div>

    <!-- Excel Formula Bar & Instant Row Filter (Visible in Excel Mode) -->
    <div id="ws-fx-bar" class="ws-fx-bar hidden">
      <span id="ws-cell-addr" class="ws-cell-addr">A1</span>
      <span class="ws-fx-symbol">fx</span>
      <input id="ws-fx-input" class="ws-fx-input" placeholder="选中单元格查看或输入数值 / =公式，按 Enter 写回原表格..." />
      <button id="ws-fx-apply-btn" class="ws-btn ws-btn-primary" style="padding:4px 9px">✓ 写入</button>
      <input id="ws-excel-filter-input" class="ws-input" style="max-width:165px;padding:4px 8px" placeholder="🔍 筛选表格行..." />
    </div>

    <!-- Main Split Area -->
    <div class="ws-main">
      <div id="ws-loading" class="ws-loading-bar"></div>

      <!-- Collapsible Drawer -->
      <aside id="ws-drawer" class="ws-drawer hidden" aria-labelledby="ws-drawer-title">
        <div class="ws-drawer-header">
          <span id="ws-drawer-title">Office 文档中心</span>
          <button id="ws-drawer-close" class="ws-btn ws-btn-icon" aria-label="收起侧栏" title="收起侧栏（Esc）">✕</button>
        </div>
        <div class="ws-drawer-tabs">
          <button class="ws-tab-btn active" data-tab="radar">会话雷达</button>
          <button class="ws-tab-btn" data-tab="outline">大纲/检索</button>
          <button class="ws-tab-btn" data-tab="replace">待填/替换</button>
          <button class="ws-tab-btn" data-tab="files">文档库</button>
        </div>
        <div id="ws-drawer-body" class="ws-drawer-body"></div>
      </aside>
      <button id="ws-drawer-dismiss" class="ws-drawer-dismiss" tabindex="-1" aria-label="收起侧栏"></button>

      <!-- Document Stage Viewport -->
      <main id="ws-viewport" class="ws-viewport">
        <div id="ws-canvas-host"></div>
      </main>
    </div>
  </div>

  <!-- Unified Lossless Quick-Edit Modal -->
  <div id="ws-edit-backdrop" class="ws-popover-backdrop hidden">
    <div class="ws-modal">
      <div class="ws-modal-head">
        <div class="ws-modal-title">
          <span>✏️ 无损快改</span>
          <span id="ws-edit-loc-badge" style="font-size:11.5px;font-weight:500;color:var(--ws-accent)"></span>
        </div>
        <button id="ws-edit-close-btn" class="ws-btn ws-btn-icon" style="padding:2px 6px">✕</button>
      </div>
      <div class="ws-modal-body">
        <textarea id="ws-edit-textarea" class="ws-textarea" rows="6" style="line-height:1.65;resize:vertical"></textarea>
        <div id="ws-edit-counter" style="margin-top:7px;font-size:11.5px;color:var(--ws-text-muted)"></div>
      </div>
      <div class="ws-modal-foot">
        <div>
          <button id="ws-edit-ask-ai-btn" class="ws-btn" style="display:none">💬 发给对话区交由 AI 处理</button>
        </div>
        <div style="display:flex;gap:6px">
          <button id="ws-edit-cancel-btn" class="ws-btn">取消 (Esc)</button>
          <button id="ws-edit-save-btn" class="ws-btn ws-btn-primary">💾 保存并写回原文件 (Ctrl+Enter)</button>
        </div>
      </div>
    </div>
  </div>

  <!-- Word Detailed Statistics Modal -->
  <div id="ws-stats-backdrop" class="ws-popover-backdrop hidden">
    <div class="ws-modal" style="max-width:480px">
      <div class="ws-modal-head">
        <div class="ws-modal-title">📊 字数与版式统计仪（学术双轨制）</div>
        <button id="ws-stats-close-btn" class="ws-btn ws-btn-icon" style="padding:2px 6px">✕</button>
      </div>
      <div id="ws-stats-modal-body" class="ws-modal-body"></div>
    </div>
  </div>

  <!-- Toast Banner -->
  <div id="ws-toast" class="ws-toast hidden"></div>
  <!-- Full-Window Drop Shield -->
  <div id="ws-drop-shield" class="ws-drop-shield hidden">
    📥 松开鼠标立即切换预览该文件（全面兼容 Word / PDF / PPT / Excel / 科研数据 / 照片图像 / 代码文本）
  </div>

  <!-- Inline Bundled Libraries -->
  <script>
{jszip_code}
  </script>
  <script>
{docx_preview_code}
  </script>
  <script type="module">
{ext_apps_code}
{app_logic_code}
  </script>
</body>
</html>
"""

    out_path = ui_dir / "app.html"
    out_path.write_text(html, encoding="utf-8", newline="\n")
    size_kb = out_path.stat().st_size / 1024
    print(f"Built {out_path} successfully ({size_kb:.1f} KiB)")


if __name__ == "__main__":
    main()
