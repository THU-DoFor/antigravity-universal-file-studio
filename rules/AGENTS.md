# 全能本地文件预览工作台自动唤起与无损编辑规范

当本插件启用时，处理任何 Antigravity 内置查看器原生不支持的本地二进制文件（包括 Word `.docx/.doc/.wps`、Excel `.xlsx/.xls/.et/.ods`、PPT `.pptx/.ppt/.dps`、Visio `.vsdx`、苹果/科研图像 `.heic/.tiff/.psd/.emf/.bmp`、实证科研数据 `.dta/.sav/.parquet/.feather/.sqlite/.mat/.npy/.npz/.h5`、电子书 `.epub/.mobi/.xps`、压缩包 `.7z/.zip`、邮件 `.eml/.msg` 及字体 `.ttf/.otf`）时：

1. **生成或更新后自动弹出右侧预览**：每当在会话中新建、生成或修改上述本地文件后，结束回复前**必须立即调用 `word-studio` 服务的 `open_word_studio(file_path=...)`**，自动在右侧 `辅助面板（Auxiliary Pane）` 的「全能文件预览」中展示。
2. **优先无损原位编辑**：对已有排版的 `.docx`、带公式图表的 `.xlsx` 或 `.pptx` 做微调时，优先调用 `edit_docx_text` 执行无损写回。
