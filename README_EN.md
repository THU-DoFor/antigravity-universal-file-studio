<div align="center">

<img src="./assets/banner.svg" alt="Universal Local File Studio Banner" width="100%" />

<br/>

# Universal Local File Studio for Google Antigravity

**A Native MCP App & Lifecycle Plugin enabling side-by-side preview, lossless quick-editing, and native file selection across 55+ non-native local file formats in Google Antigravity.**

**[简体中文文档](./README.md)** | **English**

</div>

---

## Overview

Google Antigravity's built-in `File View` natively renders source code, Markdown, PDFs, and standard web images, but displays *"This file type is not supported"* for binary Office suites (`.docx`, `.xlsx`, `.pptx`, `.wps`, `.vsdx`), Apple `.heic` & multi-page scientific `.tiff` images, econometrics/data-science datasets (`.dta`, `.sav`, `.parquet`, `.sqlite`, `.mat`, `.h5`), e-books (`.epub`, `.mobi`), archives (`.7z`, `.zip`), and font files (`.ttf`, `.otf`).

**Universal Local File Studio (v3.1.1)** mounts directly into Antigravity's **Auxiliary Pane** (side-by-side with Chat Canvas) and **Left-hand Sidebar** using the official `MCP Apps (SEP-1865)` protocol—running 100% locally offline with zero external network dependencies.

## Key Highlights

- **55+ Local File Formats Supported**:
  - **Office, WPS & Visio**: `.docx`, `.doc`, `.wps`, `.rtf`, `.odt`, `.xlsx`, `.xlsm`, `.xls`, `.et`, `.ods`, `.csv`, `.tsv`, `.pptx`, `.ppt`, `.dps`, `.odp`, `.vsdx`, `.vsd`.
  - **Photos, Scientific Scans & Design Files**: `.heic`, `.heif`, `.avif`, `.tif` / `.tiff` (multi-page & 16-bit scientific normalization), `.psd`, `.emf`, `.wmf`, `.eps`, `.bmp`, `.ico`, `.webp`, `.svg`, `.png`, `.jpg`, `.gif` — with wheel zoom, 90° rotation, EXIF camera metadata, and 1-click conversion to `PNG / JPG / WebP / PDF`.
  - **Econometrics, Data Science & Databases**: Stata (`.dta` with automatic Variable Labels dictionary tab), SPSS (`.sav`, `.zsav`), SAS (`.sas7bdat`, `.xpt`), `.parquet`, `.feather`, `.arrow`, `.sqlite` / `.db`, MATLAB (`.mat`), NumPy (`.npy`, `.npz`), HDF5 (`.h5`, `.hdf5`) — rendered in an interactive multi-tab spreadsheet grid with selection `Sum / Avg / Min / Max` and 1-click `.xlsx` export.
  - **PDF, E-Books & Fixed Layout**: `.pdf`, `.epub`, `.mobi`, `.fb2`, `.xps`, `.oxps`, `.cbz` via PyMuPDF with Retina page rendering and filmstrip navigation.
  - **Archives, Notebooks, Code/Text, Emails & Fonts**: `.7z`, `.zip`, `.tar.gz`, `.ipynb` (with inline matplotlib plots), `.md`, `.tex`, `.json`, `.py`, `.msg`, `.eml`, `.ics`, `.vcf`, `.ttf`, `.otf`, `.woff`, `.woff2`.
- **100% Lossless In-Place Quick Editing**:
  - Double-click any paragraph or academic three-line table cell in `.docx`, cell/formula in `.xlsx`/`.csv`, or slide text box in `.pptx` to edit and write back via **Diff-Preserving OpenXML Run Surgery** while preserving fonts, spacing, borders, charts, and formulas—backed by a 20-step Undo snapshot history.
- **Zero-Friction Cross-Conversation Switching (`v3.1.1`)**:
  - **💬 Conversation File Radar**: Automatically indexes local files across your recent Antigravity conversations, grouped by project & prompt for 1-click switching.
  - **🧲 Native Win32 Per-Pixel Alpha Floating OLE Drop Capsule**: Receives direct drag-and-drop file links (`text/x-moz-url`, `UniformResourceLocatorW`, `HTML Format`, `CF_HDROP`, and virtual streams) dragged straight out of Antigravity's Chat Canvas.
  - **Same-Folder Sibling Pill Bar, Live Clipboard Pill & Native OS File Picker (`GetOpenFileNameW` / Finder / Zenity)**.
- **Lifecycle Hooks (`SessionStart + PreInvocation + PostToolUse + Stop`)**:
  - Auto-opens newly generated Office/data files and supports instant `<0.5s` `PreInvocation` switching when mentioning `预览 @file` in Chat Input.

## Quick Install

```bash
git clone https://github.com/THU-DoFor/antigravity-universal-file-studio.git
cd antigravity-universal-file-studio
python install.py
```

Run smoke tests anytime with:

```bash
python tests/smoke_test.py
```

## License

Released under the [MIT License](./LICENSE).
