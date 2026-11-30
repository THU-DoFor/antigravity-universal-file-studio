---
name: word-studio
description: >-
  本地 Office 全家桶（Word .docx/.doc、Excel .xlsx/.xls/.csv、PPT .pptx/.ppt）高保真分屏预览、
  本机资源管理器选文件、双击无损改写、双轨字数统计与一键导出 PDF 指南。当生成、修改或查看任何本地 Office 文档时调用本技能。
---

# Office 本地预览工作台使用指南

本插件将右侧 **`辅助面板（Auxiliary Pane）`** 的 **「Office 预览器」** 与左侧 **`侧边栏（Left-hand Sidebar）`** 的 **「Office 工作台」** 挂载为本地全格式办公文档中心。

## 支持格式与核心能力

- **Word 文档（`.docx` / `.doc` / `.rtf` / `.odt`）**：1:1 仿真 A4 分页、章节大纲、双击段落/三线表无损快改、`【待填】` 批量填充、纯汉字 + MS Word 双轨字数仪。
- **Excel 表格（`.xlsx` / `.xlsm` / `.xls` / `.csv` / `.tsv`）**：多工作表切换、合并单元格、`fx` 公式栏、框选自动求和/均值统计、行筛选、双击单元格无损写回（100% 保留工作簿原有图表与公式）。
- **PPT 演示文稿（`.pptx` / `.ppt` / `.odp`）**：LibreOffice + PyMuPDF 像素级高清幻灯片渲染、左侧胶片缩略图、演讲者备注、`.pptx` 文本框无损快改回写。
- **本机资源管理器集成**：面板左上角点击 **「📂 本机选文件」** 即可直接弹出 Windows 原生资源管理器对话框选文件，无需手动复制路径。

## 智能体操作规范

1. **`open_word_studio`**：每当生成、导出或修改任何 `.docx/.doc/.xlsx/.xls/.csv/.pptx/.ppt` 文件后，**必须立即调用 `open_word_studio(file_path="...")`**，自动在右侧面板打开/刷新该文档预览。
2. **`inspect_docx`**：读取 Word 字数大纲、Excel 工作表维度或 PPT 各页标题与备注。
3. **`edit_docx_text`**：支持对 `.docx`（`replacements` / `node_updates`）、`.xlsx/.csv`（`sheet_name` + `excel_updates`）和 `.pptx`（`node_updates`）执行无损原位改写。
4. **`export_docx_pdf`**：将任意 Word / Excel / PPT 文档一键导出为高保真 PDF。
