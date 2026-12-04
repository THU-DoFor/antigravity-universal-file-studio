<div align="center">

<img src="./assets/banner.svg" alt="Universal Local File Studio Banner" width="100%" />

<br/>

# Universal Local File Studio · 全能本地文件预览工作台

**专为 Google Antigravity 打造的本地 55+ 种非常规/办公/科研文件分屏预览与无损快改原生插件（MCP App + Lifecycle Hooks）**

[![Version](https://img.shields.io/badge/version-v3.1.1-2563eb.svg)](https://github.com/THU-DoFor/antigravity-universal-file-studio/releases)
[![Protocol](https://img.shields.io/badge/MCP_Apps-SEP--1865-059669.svg)](https://github.com/modelcontextprotocol/ext-apps)
[![Platform](https://img.shields.io/badge/platform-Windows%20%7C%20macOS%20%7C%20Linux-475569.svg)](#30-秒极速安装)
[![Python](https://img.shields.io/badge/python-3.10%2B-3776ab.svg)](#30-秒极速安装)
[![License: MIT](https://img.shields.io/badge/License-MIT-f59e0b.svg)](./LICENSE)

**简体中文** | **[English Documentation](./README_EN.md)**

</div>

---

## 💡 为什么需要这个插件？

在 Google Antigravity 中与智能体协作撰写论文、整理实验数据或处理多媒体素材时，软件自带的内置查看器（`File View`）仅支持纯文本代码、Markdown、PDF 和常规网页图片。一旦遇到 **`.docx` Word 论文、`.xlsx` 多表数据、`.pptx` 组会课件、苹果 `.heic` 照片、多页科研 `.tiff` 插图、Stata `.dta` 面板数据或 `.7z` 压缩包**，直接点开就会提示 **`“此文件类型不支持显示”`**。

**Universal Local File Studio（全能本地文件预览工作台）** 基于 Antigravity 原生开放的 `MCP App (SEP-1865) + Plugin + Lifecycle Hooks` 架构，将右侧 **`辅助面板（Auxiliary Pane）`** 与左侧 **`侧边栏（Left-hand Sidebar）`** 直接升级为**纯本地离线、零隐私外泄、支持原位无损快改**的全能文件工作台。

---

## ✨ 五大核心特性

1. **🗂️ 5 大类 55+ 种本机非原生格式一站式兼容**  
   全面覆盖 **Office / 金山 WPS / Visio**、**手机 HEIC / 科研多页 TIFF / PSD / EMF 图像**、**Stata / SPSS / Parquet / SQLite / MATLAB 实证与实验数据**、**EPUB / MOBI 电子书** 以及 **7z / ZIP 压缩包、Jupyter Notebook、Outlook 邮件与字体文件**。
2. **✏️ OpenXML 无损结构化原位快改（100% 保样式）**  
   - **Word (`.docx`)**：双击 A4 页面上的任意段落或三线表单元格即可直接改字并写回原文件；独创 **Diff-Preserving Run Surgery** 跨 `<w:r>` 差异缝合算法，**100% 保留原有宋体/Times New Roman 字体、加粗斜体、行距、页边距与学术三线表边框**；内置 `【待填】` 占位符自动聚合填充与 **纯汉字 + MS Word 双轨字数统计仪**。
   - **Excel (`.xlsx` / `.csv`)**：支持底部多工作表切换、合并单元格、顶部 **`fx` 公式栏**、鼠标拖选实时计算 **求和 / 均值 / 最大 / 最小**，双击单元格修改数值或 `=SUM(...)` 公式无损写回（保留原工作簿图表与格式）。
   - **PPT (`.pptx`)**：像素级高清幻灯片胶片预览 + 点击本页任意文本框无损改字并实时重绘幻灯片。
   - **20 步历史快照撤销 + 一键高保真导出 PDF**。
3. **🧲 全场景极速切档矩阵（突破宿主沙箱限制）**  
   - **「💬 会话文件雷达」**：自动提取并归档近期各个历史与当前会话中生成或提及的本地文件，按项目与会话分组呈现，单击秒开；
   - **「🧲 原生 Win32 悬浮拖拽窗」**：采用纯 Win32 `UpdateLayeredWindow` 3× 超采样抗锯齿分层窗口与 COM `IDropTarget` 协议，支持直接从左侧 `对话区（Chat Canvas）` 拖动蓝色文件胶囊松手即预览（全面兼容 `text/x-moz-url`、`UniformResourceLocatorW`、`HTML Format`、`CF_HDROP` 与虚拟文件流）；
   - **「同目录快切栏」+「📋 剪贴板智能胶囊」+「📂 原生资源管理器选文件」**：打开任一论文手稿自动列出同目录补充材料、`Highlights`、`Cover_Letter` 及 `.pdf` 一键互切；复制文件或路径后顶栏自动浮现绿色快捷胶囊。
4. **⚡ 四段式生命周期钩子联动（零点击自动弹出 + 输入框前置秒切）**  
   内置 `SessionStart + PreInvocation + PostToolUse + Stop` 四段钩子（`hooks.json`）。AI 生成或修改文档后右侧自动弹出预览；将对话文件拖入左下角输入框发送 `预览 @文件名` 时，前置钩子在模型推理前第一时间完成跨进程无锁秒切。
5. **🔒 纯本地单文件沙箱，100% 数据隐私安全**  
   前端渲染引擎（`docx-preview` + `JSZip` + `@modelcontextprotocol/ext-apps`）已预打包为单一离线 HTML 资源（`ui/app.html`，约 845 KB），无需构建前端、无需联网，所有学术手稿与实验数据均不离开本机。

---

## 📊 支持格式与功能全景矩阵

| 类别 | 支持后缀 | 专属交互能力与内置工具 |
| :--- | :--- | :--- |
| **1. Office / WPS / Visio 办公套件** | Word：`.docx` `.doc` `.wps` `.rtf` `.odt`<br>Excel：`.xlsx` `.xlsm` `.xls` `.et` `.ods` `.csv` `.tsv`<br>PPT 与绘图：`.pptx` `.ppt` `.dps` `.odp` `.vsdx` `.vsd` | • Word 1:1 仿真 A4 分页、白纸/暖纸/夜读底色、章节大纲与全文检索、待填项批量替换、双轨字数统计；<br>• Excel 多 Sheet 切换、冻结行列头、`fx` 公式栏、行筛选、框选自动统计；<br>• PPT / Visio 像素级高清渲染、胶片缩略图栏、`← / →` 翻页、演讲者备注；<br>• `.docx` / `.xlsx` / `.csv` / `.pptx` 原位无损写回 + 20 步撤销 + 一键导出 PDF。 |
| **2. 手机照片、科研大图与设计稿** | `.heic` `.heif` `.avif` `.tif` `.tiff` `.psd` `.emf` `.wmf` `.eps` `.bmp` `.ico` `.tga` `.dds` `.webp` `.svg` `.png` `.jpg` `.gif` | • 鼠标滚轮无级缩放、`↻ 旋转 90°`、透明棋盘格 / 暗房黑底 / 纯白底切换；<br>• 多页科研 `.tiff`（含 16-bit 科学图像自动归一化）与动图支持 **`◀ 第 1/N 帧 ▶`** 逐页翻看；<br>• 自动提取 **EXIF 相机型号、镜头、光圈、快门、ISO、DPI**；<br>• 顶栏一键转换另存为 **`PNG` / `JPG` / `WebP` / `PDF`**。 |
| **3. 经管实证与理工科实验数据** | `.dta`（Stata） `.sav` `.zsav`（SPSS） `.sas7bdat` `.xpt`（SAS） `.parquet` `.feather` `.arrow` `.sqlite` `.sqlite3` `.db` `.mat`（MATLAB） `.npy` `.npz` `.h5` `.hdf5` | • 直接在交互式电子表格中高速预览、筛选与框选统计；<br>• Stata `.dta` 与 SPSS `.sav` 自动提取**中文变量标签（Variable Labels）**并生成独立 **「变量字典」** 标签页；<br>• SQLite 数据库、MATLAB `.mat` 与 HDF5 自动将多张表/矩阵映射为底部 Sheet 标签；<br>• 支持 **「📥 一键导出为 .xlsx 表格」**。 |
| **4. PDF、电子书与固定版式文档** | `.pdf` `.epub` `.mobi` `.fb2` `.xps` `.oxps` `.cbz` | • 基于 PyMuPDF 高清分页渲染、左侧胶片目录缩略图、键盘 `← / →` 极速翻页。 |
| **5. 压缩包、代码本、邮件、字体与文本** | 压缩包：`.7z` `.zip` `.tar` `.tar.gz` `.tgz` `.bz2` `.xz`<br>笔记本与代码文本：`.ipynb` `.md` `.tex` `.bib` `.json` `.py` `.txt`<br>邮件日程：`.msg` `.eml` `.ics` `.vcf`<br>字体：`.ttf` `.otf` `.woff` `.woff2` | • **压缩包免解压透视**：搜索包内文件并支持一键安全解压到同名目录（内置防路径穿越保护）；<br>• **Jupyter `.ipynb` 免起服务直读**：完整展示代码、文本输出与内嵌 Matplotlib 图表；<br>• **字体瀑布流试打**：实时加载字体文件并支持自定义输入任意中英文预览 14px–44px 字重效果。 |

---

## 🚀 30 秒极速安装

### 环境前置要求
- **Google Antigravity** 桌面端
- **Python 3.10+**（支持系统 Python、Anaconda / Miniconda、`venv` 或 Homebrew Python）
- *（可选推荐）* 安装 **[LibreOffice](https://www.libreoffice.org/)**（免费开源）：用于激活 PPT / Visio / 金山 WPS / 旧版 `.doc` 的 1:1 矢量渲染及 Office 一键转 PDF 能力。

### 方式一：一键脚本自动部署（推荐）

克隆本仓库并运行 `install.py`，脚本会自动安装 Python 依赖、将插件部署到 `~/.gemini/config/plugins/word-studio/`，并将您当前的 Python 解释器绝对路径自动写入配置（避免 GUI 环境变量找不到 Conda/虚拟环境）：

```bash
git clone https://github.com/THU-DoFor/antigravity-universal-file-studio.git
cd antigravity-universal-file-studio
python install.py
```

> **轻量安装选项**：若仅需 Office + 照片图像 + 电子书核心能力（不安装 `pandas` / `pyarrow` / `scipy` 等科研数据包），可运行：
> ```bash
> python install.py --minimal
> ```

### 方式二：从 GitHub Releases 下载免构建包

1. 前往 [Releases 页面](https://github.com/THU-DoFor/antigravity-universal-file-studio/releases) 下载最新源码包（如 `v3.1.1`）；
2. 解压后运行 `python install.py`（或直接将文件夹放入 `~/.gemini/config/plugins/word-studio/` 并执行 `pip install -r requirements.txt`）。

---

## 🖥️ 在 Antigravity 中的使用方式

安装完成后**无需重启软件**，Antigravity 会自动发现并启用插件：

1. **右侧分屏并排审阅（最常用）**  
   点击界面右上角 **`辅助面板（Auxiliary Pane）`** 的 **`+`** 号 → 选择 **`🧩 插件`** → 点击 **「全能文件预览」**（或在 `+` 页搜索框敲 `全能` 回车直达）。
2. **左侧全屏沉浸工作台**  
   点击左侧 **`侧边栏（Left-hand Sidebar）`** `插件` 栏下的 **「全能预览工作台」**。
3. **打开任意本机文件**  
   点击工作台左上角的蓝色 **「📂 本机选文件」** 按钮，直接从弹出的系统资源管理器中双击任意文件即可预览与快改。
4. **与 AI 对话全自动联动**  
   在任意对话中让 AI 生成或修改 `.docx` 论文、`.xlsx` 表格、`.pptx` 演示文稿或 `.dta` 数据集，生成完毕时右侧面板会**自动弹出预览**。

---

## 🛠️ 系统架构与智能体工具（MCP Tools）

```mermaid
flowchart LR
    subgraph Host["Google Antigravity Host"]
        Chat["对话区 (Chat Canvas)"]
        Hooks["Lifecycle Hooks (PostToolUse + Stop)"]
        Pane["右侧辅助面板 / 全屏工作台 (Iframe Sandbox)"]
    end

    subgraph Plugin["Universal File Studio Plugin"]
        UI["ui/app.html (docx-preview + Grid + Retina Stage)"]
        Server["server/word_studio_server.py (MCP Stdio JSON-RPC)"]
        Engines["Word Run Surgery | Excel Engine | PPT/Visio | Universal 55+ Decoder"]
        Dialog["Native OS File Dialog (Win32 / Finder / Zenity)"]
    end

    Chat -->|"调用 MCP 工具"| Server
    Hooks -->|"检测新生成文件自动唤起"| Chat
    Server -->|"600KB 分块流式传输"| UI
    UI <-->|"app.callServerTool()"| Server
    Server --> Engines
    Server --> Dialog
```

插件同时向对话智能体暴露以下 4 个标准工具（另有 14 个 `visibility: ["app"]` 内部高速流式通信接口仅供前端面板调用，不占用模型上下文 Token）：

| 工具名称 | 用途说明 |
| :--- | :--- |
| `open_word_studio` | 在右侧辅助面板打开或刷新指定本地文件预览（支持传入 `file_path` 与 `focus_query` 定位词）。 |
| `inspect_docx` | 读取 Word 双轨字数/章节大纲/待填项、Excel/Stata/SQLite 表结构或 PPT 幻灯片标题与备注摘要。 |
| `edit_docx_text` | 对 `.docx`（段落/单元格/跨 Run 占位符替换）、`.xlsx/.csv`（单元格数值与公式）或 `.pptx`（文本框）执行 100% 保样式无损写回。 |
| `export_docx_pdf` | 将本地办公文档、高清图片或电子书一键高保真导出为 `.pdf` 并返回页数与体积。 |

---

## 🧪 本地二次开发与自动化测试

前端单文件应用 `ui/app.html` 已预构建内置于仓库中，开箱即用。若您修改了 `ui/styles.css` 或 `ui/app_logic.js`，只需运行纯 Python 打包脚本即可重新生成单文件包（无需安装 Node.js）：

```bash
# 重新打包单文件 CSP 安全前端 (ui/app.html)
python ui/build_ui.py

# 运行端到端冒烟自检测试（自动校验 MCP 握手、无损写回、撤销、表格与钩子）
python tests/smoke_test.py
```

---

## 📄 开源许可协议

本项目采用 **[MIT License](./LICENSE)** 开源协议发布。欢迎提交 Issue 与 Pull Request 扩展更多专业领域格式！
