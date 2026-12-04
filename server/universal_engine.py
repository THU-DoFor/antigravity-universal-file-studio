#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Universal Non-Native Format Engine for Antigravity Local File Studio.

Covers common formats not natively supported by Antigravity's built-in File View:
1. Photos, Scientific & Design Images:
   .heic, .heif, .avif, .tif, .tiff (multi-page), .psd, .bmp, .ico, .icns, .cur,
   .tga, .dds, .webp, .eps, .emf, .wmf, .ppm, .pgm, .pbm, .jpg, .jpeg, .png, .gif, .svg
   -> Full EXIF metadata, multi-frame navigation, rotation/zoom, & 1-click convert to PNG/JPG/WebP/PDF.
2. Econometrics, Data Science & Local Databases (rendered in interactive Sheet Grid):
   .dta (Stata + variable labels), .sav/.zsav (SPSS), .sas7bdat/.xpt (SAS),
   .parquet, .feather, .arrow, .sqlite, .sqlite3, .db, .mat (MATLAB), .npy, .npz, .h5, .hdf5
   -> Multi-table tabs, row search, cell selection Sum/Avg/Min/Max, & 1-click export to .xlsx.
3. E-Books, XPS & Visio Diagrams (rendered in Paginated HD Stage):
   .epub, .mobi, .fb2, .xps, .oxps, .cbz (via PyMuPDF), .vsdx, .vsd (via LibreOffice Draw + PyMuPDF)
4. Archives, Jupyter Notebooks, Emails, Calendar/Contacts & Fonts:
   .zip, .7z, .tar, .gz, .tgz, .bz2, .xz | .ipynb | .eml, .msg, .ics, .vcf | .ttf, .otf, .woff, .woff2
"""

from __future__ import annotations

import base64
import datetime as dt
import email
from email import policy
import gzip
import html as html_lib
import io
import json
import os
import re
import shutil
import sqlite3
import subprocess
import tarfile
import tempfile
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from excel_engine import col_idx_to_letter, format_cell_display
from ppt_engine import ensure_slide_cache, find_soffice_cli

# Register HEIC/HEIF/AVIF support in Pillow if pillow-heif is installed
try:
    import pillow_heif

    pillow_heif.register_heif_opener()
    HAS_HEIF = True
except Exception:
    HAS_HEIF = False

IMAGE_EXTS = {
    ".heic",
    ".heif",
    ".avif",
    ".tif",
    ".tiff",
    ".psd",
    ".bmp",
    ".ico",
    ".cur",
    ".icns",
    ".tga",
    ".dds",
    ".webp",
    ".ppm",
    ".pgm",
    ".pbm",
    ".pcx",
    ".eps",
    ".emf",
    ".wmf",
    ".jpg",
    ".jpeg",
    ".png",
    ".gif",
    ".svg",
}

DATA_GRID_EXTS = {
    ".dta",
    ".sav",
    ".zsav",
    ".sas7bdat",
    ".xpt",
    ".parquet",
    ".feather",
    ".arrow",
    ".sqlite",
    ".sqlite3",
    ".db",
    ".mat",
    ".npy",
    ".npz",
    ".h5",
    ".hdf5",
}

EBOOK_FITZ_EXTS = {".pdf", ".epub", ".mobi", ".fb2", ".xps", ".oxps", ".cbz"}
VISIO_EXTS = {".vsdx", ".vsd"}

ARCHIVE_EXTS = {".zip", ".7z", ".tar", ".tgz", ".gz", ".bz2", ".xz"}
NOTEBOOK_EXTS = {".ipynb"}
EMAIL_EXTS = {".eml", ".msg", ".ics", ".vcf"}
FONT_EXTS = {".ttf", ".otf", ".woff", ".woff2"}
TEXT_CODE_EXTS = {
    ".md", ".markdown", ".tex", ".bib", ".txt", ".log",
    ".json", ".yaml", ".yml", ".toml", ".ini", ".cfg",
    ".py", ".js", ".ts", ".jsx", ".tsx", ".sh", ".ps1", ".bat",
    ".sql", ".xml", ".html", ".htm", ".css", ".c", ".cpp", ".h", ".hpp", ".m", ".r",
}

WPS_WORD_EXTS = {".wps"}
WPS_EXCEL_EXTS = {".et", ".ods"}
WPS_PPT_EXTS = {".dps"}


def _file_info(p: Path) -> Dict[str, Any]:
    st = p.stat()
    return {
        "path": str(p),
        "name": p.name,
        "parentDir": str(p.parent),
        "sizeBytes": st.st_size,
        "mtimeNs": st.st_mtime_ns,
        "modifiedAt": dt.datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
        "ext": p.suffix.lower(),
    }


# ============================================================================
# 1. Photo, Scientific Image & Vector/PSD Engine
# ============================================================================

EXIF_TAG_CN = {
    "Make": "相机制造商",
    "Model": "相机型号",
    "LensModel": "镜头型号",
    "DateTimeOriginal": "拍摄时间",
    "DateTime": "修改时间",
    "ExposureTime": "曝光时间",
    "FNumber": "光圈值",
    "ISOSpeedRatings": "ISO 感光度",
    "FocalLength": "焦距",
    "Software": "处理软件",
    "ColorSpace": "色彩空间",
    "Orientation": "方向标记",
}


def _extract_exif_dict(img: Any) -> List[Dict[str, str]]:
    from PIL import ExifTags

    items: List[Dict[str, str]] = []
    try:
        exif = img.getexif()
        if not exif:
            return items
        tag_map = ExifTags.TAGS
        # Also pull IFD Exif sub-block (0x8769) where LensModel/DateTimeOriginal/ISO live
        merged: Dict[int, Any] = dict(exif.items())
        try:
            sub_ifd = exif.get_ifd(0x8769)
            if sub_ifd:
                merged.update(sub_ifd)
        except Exception:
            pass
        for tag_id, val in merged.items():
            name = tag_map.get(tag_id, str(tag_id))
            if name in EXIF_TAG_CN and val is not None:
                val_str = str(val).strip()
                if val_str and len(val_str) < 120:
                    if name == "FNumber":
                        try:
                            val_str = f"f/{float(val):.1f}"
                        except Exception:
                            pass
                    elif name == "FocalLength":
                        try:
                            val_str = f"{float(val):.1f} mm"
                        except Exception:
                            pass
                    items.append({"label": EXIF_TAG_CN[name], "value": val_str})
    except Exception:
        pass
    return items


def _render_vector_via_lo_or_fitz(p: Path) -> bytes:
    """Render .svg, .emf, .wmf, .eps to crisp PNG bytes via PyMuPDF or LibreOffice."""
    import fitz

    fitz.TOOLS.mupdf_display_errors(False)
    ext = p.suffix.lower()
    if ext == ".svg":
        with fitz.open(str(p)) as doc:
            page = doc[0]
            scale = min(4.0, max(1.0, 1600.0 / max(1.0, page.rect.width)))
            pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=True)
            return pix.tobytes("png")

    soffice = find_soffice_cli()
    if not soffice:
        raise RuntimeError(f"当前环境缺少矢量转换器，无法渲染 {ext} 文件。")
    with tempfile.TemporaryDirectory(prefix="os_vec_") as tmp_dir:
        tmp_p = Path(tmp_dir)
        profile_uri = (tmp_p / "lo_profile").resolve().as_uri()
        clean_env = os.environ.copy()
        clean_env.pop("PYTHONHOME", None)
        clean_env.pop("PYTHONPATH", None)
        subprocess.run(
            [
                soffice,
                f"-env:UserInstallation={profile_uri}",
                "--headless",
                "--norestore",
                "--invisible",
                "--convert-to",
                "pdf",
                "--outdir",
                str(tmp_p),
                str(p),
            ],
            stdin=subprocess.DEVNULL,
            capture_output=True,
            timeout=45,
            env=clean_env,
        )
        pdf_p = tmp_p / f"{p.stem}.pdf"
        if not pdf_p.is_file():
            raise RuntimeError(f"无法将 {p.name} 渲染为预览图像。")
        with fitz.open(str(pdf_p)) as doc:
            page = doc[0]
            scale = min(3.0, max(1.0, 1600.0 / max(1.0, page.rect.width)))
            pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
            return pix.tobytes("png")


def analyze_image_file(
    file_path: str, frame_index: int = 0, include_image_data: bool = True
) -> Dict[str, Any]:
    from PIL import Image, ImageOps

    p = Path(file_path).expanduser().resolve()
    ext = p.suffix.lower()
    fi = _file_info(p)

    if ext in (".svg", ".emf", ".wmf"):
        png_bytes = _render_vector_via_lo_or_fitz(p) if include_image_data else b""
        w, h = 0, 0
        if png_bytes:
            with Image.open(io.BytesIO(png_bytes)) as im:
                w, h = im.size
        return {
            "docKind": "image",
            "canEdit": False,
            "fileInfo": fi,
            "stats": {
                "format": ext.lstrip(".").upper(),
                "width": w,
                "height": h,
                "mode": "Vector -> RGBA",
                "frameCount": 1,
                "frameIndex": 0,
                "exifCount": 0,
            },
            "exif": [],
            "imageBase64": base64.b64encode(png_bytes).decode("ascii") if png_bytes else "",
            "imageMime": "image/png",
        }

    try:
        with Image.open(io.BytesIO(p.read_bytes())) as img:
            orig_format = img.format or ext.lstrip(".").upper()
            n_frames = getattr(img, "n_frames", 1) or 1
            frame_idx = max(0, min(frame_index, n_frames - 1))
            if frame_idx > 0:
                try:
                    img.seek(frame_idx)
                except Exception:
                    frame_idx = 0

            exif_list = _extract_exif_dict(img)
            dpi = img.info.get("dpi")
            if dpi and isinstance(dpi, tuple) and len(dpi) >= 2:
                try:
                    exif_list.insert(
                        0, {"label": "打印分辨率", "value": f"{round(float(dpi[0]))} × {round(float(dpi[1]))} DPI"}
                    )
                except Exception:
                    pass

            # Apply EXIF orientation for upright display
            work = ImageOps.exif_transpose(img)
            orig_w, orig_h = work.size
            orig_mode = work.mode

            b64_str = ""
            mime = "image/png"
            if include_image_data:
                # Normalize 16-bit / CMYK / Palette / Float scientific TIFF arrays to displayable RGB/RGBA
                if work.mode in ("I;16", "I;16L", "I;16B", "I", "F"):
                    import numpy as np

                    arr = np.asarray(work, dtype=np.float64)
                    lo, hi = float(np.nanmin(arr)), float(np.nanmax(arr))
                    if hi > lo:
                        arr = ((arr - lo) / (hi - lo) * 255.0).clip(0, 255).astype(np.uint8)
                    else:
                        arr = np.zeros_like(arr, dtype=np.uint8)
                    work = Image.fromarray(arr, mode="L")
                elif work.mode not in ("RGB", "RGBA", "L"):
                    work = work.convert("RGBA" if "A" in work.mode or work.mode == "P" else "RGB")

                # Cap preview dimension at 2200px for snappy transfer while keeping crisp detail
                max_dim = 2200
                if max(work.size) > max_dim:
                    work.thumbnail((max_dim, max_dim), Image.Resampling.LANCZOS)

                buf = io.BytesIO()
                if work.mode == "RGBA" or ext in (".png", ".ico", ".webp", ".psd", ".tif", ".tiff"):
                    work.save(buf, format="PNG", optimize=True)
                    mime = "image/png"
                else:
                    if work.mode != "RGB":
                        work = work.convert("RGB")
                    work.save(buf, format="JPEG", quality=90)
                    mime = "image/jpeg"
                b64_str = base64.b64encode(buf.getvalue()).decode("ascii")

            return {
                "docKind": "image",
                "canEdit": False,
                "fileInfo": fi,
                "stats": {
                    "format": orig_format,
                    "width": orig_w,
                    "height": orig_h,
                    "mode": orig_mode,
                    "frameCount": n_frames,
                    "frameIndex": frame_idx,
                    "exifCount": len(exif_list),
                },
                "exif": exif_list,
                "imageBase64": b64_str,
                "imageMime": mime,
            }
    except Exception:
        # Fallback to LibreOffice / fitz (e.g. complex .eps or .psd variants)
        png_bytes = _render_vector_via_lo_or_fitz(p) if include_image_data else b""
        w, h = 0, 0
        if png_bytes:
            with Image.open(io.BytesIO(png_bytes)) as im:
                w, h = im.size
        return {
            "docKind": "image",
            "canEdit": False,
            "fileInfo": fi,
            "stats": {
                "format": ext.lstrip(".").upper(),
                "width": w,
                "height": h,
                "mode": "RGB",
                "frameCount": 1,
                "frameIndex": 0,
                "exifCount": 0,
            },
            "exif": [],
            "imageBase64": base64.b64encode(png_bytes).decode("ascii") if png_bytes else "",
            "imageMime": "image/png",
        }


def convert_image_format(file_path: str, target_ext: str, output_path: Optional[Path] = None) -> Dict[str, Any]:
    from PIL import Image, ImageOps

    src = Path(file_path).expanduser().resolve()
    target_ext = target_ext.lower().lstrip(".")
    dst = output_path if output_path is not None else src.with_suffix(f".{target_ext}")
    if dst == src:
        dst = src.with_name(f"{src.stem}_converted.{target_ext}")

    if src.suffix.lower() in (".svg", ".emf", ".wmf", ".eps"):
        png_bytes = _render_vector_via_lo_or_fitz(src)
        img = Image.open(io.BytesIO(png_bytes))
    else:
        img = ImageOps.exif_transpose(Image.open(io.BytesIO(src.read_bytes())))

    if target_ext in ("jpg", "jpeg"):
        if img.mode in ("RGBA", "LA", "P"):
            bg = Image.new("RGB", img.size, (255, 255, 255))
            rgba = img.convert("RGBA")
            bg.paste(rgba, mask=rgba.split()[3])
            img = bg
        elif img.mode != "RGB":
            img = img.convert("RGB")
        img.save(str(dst), format="JPEG", quality=95)
    elif target_ext == "png":
        if img.mode not in ("RGB", "RGBA", "L"):
            img = img.convert("RGBA")
        img.save(str(dst), format="PNG")
    elif target_ext == "webp":
        img.save(str(dst), format="WEBP", quality=92)
    elif target_ext == "pdf":
        if img.mode in ("RGBA", "P"):
            img = img.convert("RGB")
        img.save(str(dst), format="PDF", resolution=300.0)
    else:
        raise ValueError(f"不支持的目标图片格式：{target_ext}")

    return {
        "ok": True,
        "outputPath": str(dst),
        "outputName": dst.name,
        "sizeBytes": dst.stat().st_size,
    }


# ============================================================================
# 2. Econometrics, Parquet, SQLite, MATLAB, NumPy & HDF5 -> Interactive Grid
# ============================================================================


def _dataframe_to_grid_payload(
    df: Any,
    file_info: Dict[str, Any],
    sheet_names: List[str],
    active_sheet: str,
    max_rows: int = 400,
    max_cols: int = 60,
    col_subtitles: Optional[Dict[str, str]] = None,
) -> Dict[str, Any]:
    import pandas as pd

    total_rows, total_cols = df.shape
    shown_rows = min(total_rows, max_rows)
    shown_cols = min(total_cols, max_cols)
    sub_df = df.iloc[:shown_rows, :shown_cols]

    col_names = [str(c) for c in sub_df.columns]
    col_headers = [f"{col_idx_to_letter(i)} · {col_names[i]}" for i in range(shown_cols)]
    col_widths = [max(96, min(260, len(h) * 10 + 24)) for h in col_names]

    grid: List[List[Dict[str, Any]]] = []
    # Optional Row 0: Variable Labels row (for Stata / SPSS!)
    if col_subtitles:
        lbl_row = []
        for cn in col_names:
            lbl = col_subtitles.get(cn, "")
            lbl_row.append(
                {
                    "v": f"[{lbl}]" if lbl else "",
                    "raw": lbl,
                    "s": {"b": True, "i": True, "bg": "#FEF3C7"},
                }
            )
        grid.append(lbl_row)

    numeric_cnt = 0
    non_empty = 0
    for r_idx in range(shown_rows):
        row_cells: List[Dict[str, Any]] = []
        for c_idx in range(shown_cols):
            val = sub_df.iat[r_idx, c_idx]
            try:
                is_na = bool(pd.isna(val))
            except Exception:
                is_na = val is None
            if is_na:
                row_cells.append({"v": "", "raw": ""})
                continue
            non_empty += 1
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                fval = float(val)
                disp = format_cell_display(val)
                row_cells.append({"v": disp, "raw": disp, "num": fval})
                numeric_cnt += 1
            else:
                disp = format_cell_display(val)
                row_cells.append({"v": disp, "raw": disp})
        grid.append(row_cells)

    return {
        "docKind": "excel",
        "canEdit": False,
        "canExportXlsx": True,
        "fileInfo": file_info,
        "sheetNames": sheet_names,
        "activeSheet": active_sheet,
        "stats": {
            "sheetCount": len(sheet_names),
            "totalRows": int(total_rows),
            "totalCols": int(total_cols),
            "shownRows": int(shown_rows),
            "shownCols": int(shown_cols),
            "nonEmptyCells": non_empty,
            "numericCells": numeric_cnt,
            "formulaCells": 0,
        },
        "sheetData": {
            "colHeaders": col_headers,
            "colWidths": col_widths,
            "mergedRanges": [],
            "rows": grid,
        },
    }


def analyze_scientific_data(
    file_path: str,
    sheet_name: Optional[str] = None,
    max_rows: int = 400,
    max_cols: int = 60,
) -> Dict[str, Any]:
    import numpy as np
    import pandas as pd

    p = Path(file_path).expanduser().resolve()
    ext = p.suffix.lower()
    fi = _file_info(p)

    if ext == ".dta":
        reader = pd.io.stata.StataReader(str(p))
        var_labels = reader.variable_labels()
        df = pd.read_stata(str(p), convert_categoricals=True)
        sheets = ["数据预览 (Data)", "变量字典 (Variable Labels)"]
        chosen = sheet_name if sheet_name in sheets else sheets[0]
        if chosen == sheets[1]:
            dict_df = pd.DataFrame(
                [
                    {
                        "变量名 (Variable)": col,
                        "数据类型 (Dtype)": str(df[col].dtype),
                        "变量标签 (Label)": var_labels.get(col, ""),
                        "非空样本数 (N)": int(df[col].notna().sum()),
                    }
                    for col in df.columns
                ]
            )
            return _dataframe_to_grid_payload(dict_df, fi, sheets, chosen, max_rows, max_cols)
        return _dataframe_to_grid_payload(
            df, fi, sheets, chosen, max_rows, max_cols, col_subtitles=var_labels
        )

    if ext in (".sav", ".zsav"):
        import pyreadstat

        df, meta = pyreadstat.read_sav(str(p))
        var_labels = dict(zip(meta.column_names, meta.column_labels or []))
        sheets = ["数据预览 (Data)", "变量字典 (Variable Labels)"]
        chosen = sheet_name if sheet_name in sheets else sheets[0]
        if chosen == sheets[1]:
            dict_df = pd.DataFrame(
                [
                    {
                        "变量名": col,
                        "标签": var_labels.get(col, "") or "",
                        "非空样本数": int(df[col].notna().sum()),
                    }
                    for col in df.columns
                ]
            )
            return _dataframe_to_grid_payload(dict_df, fi, sheets, chosen, max_rows, max_cols)
        return _dataframe_to_grid_payload(
            df, fi, sheets, chosen, max_rows, max_cols, col_subtitles=var_labels
        )

    if ext in (".sas7bdat", ".xpt"):
        df = pd.read_sas(str(p))
        return _dataframe_to_grid_payload(df, fi, [p.stem], p.stem, max_rows, max_cols)

    if ext == ".parquet":
        df = pd.read_parquet(str(p))
        return _dataframe_to_grid_payload(df, fi, [p.stem], p.stem, max_rows, max_cols)

    if ext in (".feather", ".arrow"):
        df = pd.read_feather(str(p))
        return _dataframe_to_grid_payload(df, fi, [p.stem], p.stem, max_rows, max_cols)

    if ext in (".sqlite", ".sqlite3", ".db"):
        uri = p.as_uri() + "?mode=ro"
        conn = sqlite3.connect(uri, uri=True)
        try:
            cur = conn.cursor()
            cur.execute(
                "SELECT name FROM sqlite_master WHERE type IN ('table','view') AND name NOT LIKE 'sqlite_%' ORDER BY name"
            )
            tables = [r[0] for r in cur.fetchall()]
            if not tables:
                df = pd.DataFrame([{"提示": "该 SQLite 数据库中暂无数据表"}])
                return _dataframe_to_grid_payload(df, fi, ["(空库)"], "(空库)")
            chosen = sheet_name if sheet_name in tables else tables[0]
            safe_tbl = chosen.replace('"', '""')
            df = pd.read_sql_query(f'SELECT * FROM "{safe_tbl}" LIMIT {max_rows}', conn)
            count_cur = conn.execute(f'SELECT COUNT(*) FROM "{safe_tbl}"')
            real_total = int(count_cur.fetchone()[0])
            payload = _dataframe_to_grid_payload(df, fi, tables, chosen, max_rows, max_cols)
            payload["stats"]["totalRows"] = real_total
            return payload
        finally:
            conn.close()

    if ext == ".mat":
        import scipy.io

        mat = scipy.io.loadmat(str(p), squeeze_me=True)
        keys = [k for k in mat.keys() if not k.startswith("__")]
        if not keys:
            df = pd.DataFrame([{"提示": "未发现可展示矩阵变量"}])
            return _dataframe_to_grid_payload(df, fi, ["MAT"], "MAT")
        chosen = sheet_name if sheet_name in keys else keys[0]
        arr = np.asarray(mat[chosen])
        if arr.ndim == 0:
            df = pd.DataFrame([[arr.item()]], columns=[chosen])
        elif arr.ndim == 1:
            df = pd.DataFrame(arr[:max_rows], columns=[chosen])
        else:
            reshaped = arr.reshape(arr.shape[0], -1)
            df = pd.DataFrame(reshaped[:max_rows, :max_cols])
        return _dataframe_to_grid_payload(df, fi, keys, chosen, max_rows, max_cols)

    if ext in (".npy", ".npz"):
        if ext == ".npy":
            arr = np.load(str(p), mmap_mode="r", allow_pickle=False)
            chosen = f"array {arr.shape} ({arr.dtype})"
            keys = [chosen]
        else:
            with np.load(str(p), allow_pickle=False) as archive:
                keys = archive.files
                if not keys:
                    return _dataframe_to_grid_payload(pd.DataFrame(), fi, ["(空)"], "(空)")
                chosen = sheet_name if sheet_name in keys else keys[0]
                arr = archive[chosen]
        rows = arr.shape[0] if arr.ndim else 1
        cols = int(np.prod(arr.shape[1:])) if arr.ndim > 1 else 1
        if arr.ndim == 0:
            df = pd.DataFrame([[arr.item()]])
        elif arr.ndim == 1:
            df = pd.DataFrame(arr[:max_rows], columns=[chosen])
        else:
            reshaped = arr.reshape(rows, cols)
            df = pd.DataFrame(reshaped[:max_rows, :max_cols])
        payload = _dataframe_to_grid_payload(df, fi, keys, chosen, max_rows, max_cols)
        payload["stats"].update(totalRows=rows, totalCols=cols)
        return payload

    if ext in (".h5", ".hdf5"):
        import h5py

        datasets: List[str] = []
        with h5py.File(str(p), "r") as hf:
            hf.visititems(
                lambda name, obj: datasets.append(name)
                if isinstance(obj, h5py.Dataset)
                else None
            )
            if not datasets:
                df = pd.DataFrame([{"提示": "HDF5 文件中无 Dataset 节点"}])
                return _dataframe_to_grid_payload(df, fi, ["HDF5"], "HDF5")
            chosen = sheet_name if sheet_name in datasets else datasets[0]
            ds = hf[chosen]
            arr = np.asarray(ds[:max_rows])
            if arr.ndim <= 1:
                df = pd.DataFrame(arr, columns=[chosen.split("/")[-1]])
            else:
                df = pd.DataFrame(arr.reshape(arr.shape[0], -1)[:, :max_cols])
        return _dataframe_to_grid_payload(df, fi, datasets[:30], chosen, max_rows, max_cols)

    raise ValueError(f"暂不支持的数据集格式：{ext}")


def export_scientific_data_to_xlsx(file_path: str, sheet_name: Optional[str] = None) -> Dict[str, Any]:
    import pandas as pd

    src = Path(file_path).expanduser().resolve()
    dst = src.with_suffix(".xlsx")
    ext = src.suffix.lower()

    if ext == ".dta":
        df = pd.read_stata(str(src))
    elif ext in (".sav", ".zsav"):
        import pyreadstat

        df, _ = pyreadstat.read_sav(str(src))
    elif ext == ".parquet":
        df = pd.read_parquet(str(src))
    elif ext in (".feather", ".arrow"):
        df = pd.read_feather(str(src))
    elif ext in (".sqlite", ".sqlite3", ".db"):
        conn = sqlite3.connect(src.as_uri() + "?mode=ro", uri=True)
        try:
            tbls = [
                r[0]
                for r in conn.execute(
                    "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'"
                ).fetchall()
            ]
            chosen = sheet_name if sheet_name in tbls else tbls[0]
            df = pd.read_sql_query(f'SELECT * FROM "{chosen}" LIMIT 50000', conn)
        finally:
            conn.close()
    else:
        grid = analyze_scientific_data(str(src), sheet_name=sheet_name, max_rows=20000)
        rows = [[c.get("v", "") for c in r] for r in grid["sheetData"]["rows"]]
        df = pd.DataFrame(rows, columns=grid["sheetData"]["colHeaders"])

    df.to_excel(str(dst), index=False)
    return {
        "ok": True,
        "outputPath": str(dst),
        "outputName": dst.name,
        "sizeBytes": dst.stat().st_size,
    }


# ============================================================================
# 3. E-Books (.epub/.mobi/.fb2/.xps/.cbz) & Visio (.vsdx/.vsd) -> Paginated HD Stage
# ============================================================================


def ensure_ebook_or_visio_cache(file_path: Path, cache_root: Path) -> Path:
    return ensure_slide_cache(file_path, cache_root, "paginated|", _render_paginated_file)


def _render_paginated_file(file_path: Path, slot: Path) -> dict:
    import fitz

    fitz.TOOLS.mupdf_display_errors(False)
    fitz.TOOLS.mupdf_display_warnings(False)

    ext = file_path.suffix.lower()

    if ext in VISIO_EXTS:
        soffice = find_soffice_cli()
        if not soffice:
            raise RuntimeError("未检测到 LibreOffice，无法预览 Visio 流程图。")
        with tempfile.TemporaryDirectory(prefix="os_vsd_") as tmp_dir:
            tmp_p = Path(tmp_dir)
            profile_uri = (tmp_p / "lo_profile").resolve().as_uri()
            clean_env = os.environ.copy()
            clean_env.pop("PYTHONHOME", None)
            clean_env.pop("PYTHONPATH", None)
            subprocess.run(
                [
                    soffice,
                    f"-env:UserInstallation={profile_uri}",
                    "--headless",
                    "--norestore",
                    "--invisible",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    str(tmp_p),
                    str(file_path),
                ],
                stdin=subprocess.DEVNULL,
                capture_output=True,
                timeout=60,
                env=clean_env,
            )
            gen_pdf = tmp_p / f"{file_path.stem}.pdf"
            if not gen_pdf.is_file():
                raise RuntimeError("Visio 文件转换预览失败。")
            shutil.copy2(gen_pdf, slot / "deck.pdf")
        doc_target = slot / "deck.pdf"
    else:
        # PyMuPDF opens .epub, .mobi, .fb2, .xps, .oxps, .cbz directly!
        doc_target = file_path

    thumbs_b64: List[str] = []
    titles: List[str] = []
    with fitz.open(str(doc_target)) as doc:
        if doc.is_reflowable:
            # Layout EPUB/FB2/MOBI cleanly onto crisp A5/B5 reading pages!
            doc.layout(fitz.Rect(0, 0, 520, 720), fontsize=12.5)
        page_count = min(len(doc), 300)
        toc = doc.get_toc()  # [[lvl, title, page_num_1based], ...]
        page_to_title = {}
        for item in toc:
            if len(item) >= 3 and item[2] not in page_to_title:
                page_to_title[item[2] - 1] = str(item[1]).strip()

        w_pt = round(doc[0].rect.width, 1) if page_count > 0 else 520.0
        h_pt = round(doc[0].rect.height, 1) if page_count > 0 else 720.0

        # Also save a rendered deck.pdf for fast random-access HD page renders!
        if doc_target != (slot / "deck.pdf"):
            if ext == ".pdf":
                shutil.copy2(doc_target, slot / "deck.pdf")
            else:
                pdf_bytes = doc.convert_to_pdf()
                (slot / "deck.pdf").write_bytes(pdf_bytes)

    with fitz.open(str(slot / "deck.pdf")) as pdf_doc:
        page_count = min(len(pdf_doc), 300)
        for i in range(page_count):
            page = pdf_doc[i]
            # Limit filmstrip inline JPEG thumbnails to first 36 pages so bundle opens in <0.25s
            if i < 36:
                sc = 190.0 / max(1.0, page.rect.width)
                pix = page.get_pixmap(matrix=fitz.Matrix(sc, sc), alpha=False)
                thumbs_b64.append(base64.b64encode(pix.tobytes("jpeg", jpg_quality=70)).decode("ascii"))
            else:
                thumbs_b64.append("")
            titles.append(page_to_title.get(i, f"第 {i + 1} 页"))
            if i == 0:
                sc_hd = 1500.0 / max(1.0, page.rect.width)
                pix_hd = page.get_pixmap(matrix=fitz.Matrix(sc_hd, sc_hd), alpha=False)
                (slot / "slide_0.png").write_bytes(pix_hd.tobytes("png"))

    return {
        "slideCount": page_count,
        "widthPt": w_pt,
        "heightPt": h_pt,
        "titles": titles,
        "thumbsJpegBase64": thumbs_b64,
    }


def analyze_ebook_or_visio(file_path: str, cache_root: Path) -> Dict[str, Any]:
    from ppt_engine import read_hd_slide_png_base64

    p = Path(file_path).expanduser().resolve()
    slot = ensure_ebook_or_visio_cache(p, cache_root)
    meta = json.loads((slot / "meta.json").read_text(encoding="utf-8"))
    first_hd = read_hd_slide_png_base64(slot, 0) if meta["slideCount"] > 0 else ""

    slides = [
        {
            "slideIndex": i,
            "title": meta["titles"][i] if i < len(meta["titles"]) else f"第 {i + 1} 页",
            "thumbJpegBase64": meta["thumbsJpegBase64"][i]
            if i < len(meta["thumbsJpegBase64"])
            else "",
            "shapes": [],
            "notes": "",
        }
        for i in range(meta["slideCount"])
    ]
    return {
        "docKind": "ppt",
        "subKind": "ebook" if p.suffix.lower() in EBOOK_FITZ_EXTS else "visio",
        "canEdit": False,
        "fileInfo": _file_info(p),
        "stats": {
            "slideCount": meta["slideCount"],
            "widthPt": meta["widthPt"],
            "heightPt": meta["heightPt"],
            "cjkHanTotal": 0,
            "editableTextBlocks": 0,
        },
        "slides": slides,
        "initialSlideIndex": 0,
        "initialSlidePngBase64": first_hd,
    }


# ============================================================================
# 4. Rich Inspector: Archives, Jupyter Notebooks, Emails/ICS/VCF & Fonts
# ============================================================================


def analyze_inspector_file(file_path: str) -> Dict[str, Any]:
    p = Path(file_path).expanduser().resolve()
    ext = p.suffix.lower()
    fi = _file_info(p)

    # ---- Archives (.zip, .7z, .tar, .tgz, .gz, .bz2, .xz) ----
    if ext in ARCHIVE_EXTS or p.name.lower().endswith((".tar.gz", ".tar.bz2", ".tar.xz")):
        entries: List[Dict[str, Any]] = []
        total_uncompressed = 0
        if zipfile.is_zipfile(p):
            with zipfile.ZipFile(p, "r") as zf:
                for info in zf.infolist()[:500]:
                    if info.is_dir():
                        continue
                    total_uncompressed += info.file_size
                    dt_str = "%04d-%02d-%02d %02d:%02d" % info.date_time[:5]
                    entries.append(
                        {
                            "name": info.filename,
                            "sizeBytes": info.file_size,
                            "compressedBytes": info.compress_size,
                            "modifiedAt": dt_str,
                        }
                    )
        elif tarfile.is_tarfile(p):
            with tarfile.open(p, "r:*") as tf:
                for mem in tf.getmembers()[:500]:
                    if not mem.isfile():
                        continue
                    total_uncompressed += mem.size
                    entries.append(
                        {
                            "name": mem.name,
                            "sizeBytes": mem.size,
                            "compressedBytes": mem.size,
                            "modifiedAt": dt.datetime.fromtimestamp(mem.mtime).strftime(
                                "%Y-%m-%d %H:%M"
                            ),
                        }
                    )
        elif ext == ".7z":
            import py7zr

            with py7zr.SevenZipFile(p, mode="r") as z7:
                for info in z7.list()[:500]:
                    if info.is_directory:
                        continue
                    total_uncompressed += info.uncompressed
                    entries.append(
                        {
                            "name": info.filename,
                            "sizeBytes": info.uncompressed,
                            "compressedBytes": info.compressed or info.uncompressed,
                            "modifiedAt": info.creationtime.strftime("%Y-%m-%d %H:%M")
                            if info.creationtime
                            else "",
                        }
                    )
        elif ext == ".gz":
            with gzip.open(p, "rb") as gf:
                chunk = gf.read(1024 * 1024 * 5)
                total_uncompressed = len(chunk)
            entries.append(
                {
                    "name": p.stem,
                    "sizeBytes": total_uncompressed,
                    "compressedBytes": fi["sizeBytes"],
                    "modifiedAt": fi["modifiedAt"],
                }
            )

        return {
            "docKind": "inspector",
            "inspectorType": "archive",
            "canEdit": False,
            "fileInfo": fi,
            "stats": {
                "entryCount": len(entries),
                "totalUncompressed": total_uncompressed,
                "compressedSize": fi["sizeBytes"],
            },
            "entries": entries,
        }

    # ---- Jupyter Notebook (.ipynb) ----
    if ext == ".ipynb":
        raw = json.loads(p.read_text(encoding="utf-8", errors="replace"))
        cells_out = []
        code_cnt = 0
        md_cnt = 0
        for c in raw.get("cells", [])[:200]:
            ctype = c.get("cell_type", "code")
            if ctype == "code":
                code_cnt += 1
            else:
                md_cnt += 1
            src = "".join(c.get("source", [])) if isinstance(c.get("source"), list) else str(c.get("source", ""))
            outs = []
            for o in c.get("outputs", [])[:10]:
                if "text" in o:
                    tx = "".join(o["text"]) if isinstance(o["text"], list) else str(o["text"])
                    outs.append({"kind": "text", "value": tx[:4000]})
                elif "data" in o:
                    d = o["data"]
                    if "image/png" in d:
                        b64 = "".join(d["image/png"]) if isinstance(d["image/png"], list) else d["image/png"]
                        outs.append({"kind": "image/png", "value": b64.strip()})
                    elif "text/plain" in d:
                        tx = "".join(d["text/plain"]) if isinstance(d["text/plain"], list) else str(d["text/plain"])
                        outs.append({"kind": "text", "value": tx[:4000]})
            cells_out.append(
                {
                    "cellType": ctype,
                    "executionCount": c.get("execution_count"),
                    "source": src,
                    "outputs": outs,
                }
            )
        return {
            "docKind": "inspector",
            "inspectorType": "notebook",
            "canEdit": False,
            "fileInfo": fi,
            "stats": {"cellCount": len(cells_out), "codeCells": code_cnt, "mdCells": md_cnt},
            "cells": cells_out,
        }

    # ---- Fonts (.ttf, .otf, .woff, .woff2) ----
    if ext in FONT_EXTS:
        from fontTools.ttLib import TTFont

        font = TTFont(str(p))
        names = {}
        for rec in font["name"].names:
            try:
                names[rec.nameID] = rec.toUnicode()
            except Exception:
                pass
        family = names.get(16) or names.get(1) or p.stem
        subfamily = names.get(17) or names.get(2) or "Regular"
        version = names.get(5) or ""
        glyph_count = len(font.getGlyphOrder())
        font.close()

        mime_map = {
            ".ttf": "font/ttf",
            ".otf": "font/otf",
            ".woff": "font/woff",
            ".woff2": "font/woff2",
        }
        raw_b = p.read_bytes()
        font_b64 = base64.b64encode(raw_b).decode("ascii") if len(raw_b) < 8 * 1024 * 1024 else ""
        return {
            "docKind": "inspector",
            "inspectorType": "font",
            "canEdit": False,
            "fileInfo": fi,
            "stats": {
                "family": family,
                "subfamily": subfamily,
                "version": version,
                "glyphCount": glyph_count,
            },
            "fontMime": mime_map.get(ext, "font/ttf"),
            "fontBase64": font_b64,
        }

    # ---- Emails & Contacts (.eml, .msg, .ics, .vcf) ----
    if ext == ".eml":
        msg = email.message_from_bytes(p.read_bytes(), policy=policy.default)
        body_text = ""
        attachments = []
        if msg.is_multipart():
            for part in msg.walk():
                fn = part.get_filename()
                if fn:
                    attachments.append(fn)
                elif part.get_content_type() == "text/plain" and not body_text:
                    body_text = part.get_content()
                elif part.get_content_type() == "text/html" and not body_text:
                    raw_html = part.get_content()
                    body_text = re.sub(r"<[^>]+>", " ", raw_html)
        else:
            body_text = msg.get_content()
        return {
            "docKind": "inspector",
            "inspectorType": "email",
            "canEdit": False,
            "fileInfo": fi,
            "stats": {"attachmentCount": len(attachments)},
            "headers": {
                "subject": str(msg.get("subject", "(无主题)")),
                "from": str(msg.get("from", "")),
                "to": str(msg.get("to", "")),
                "date": str(msg.get("date", "")),
            },
            "attachments": attachments,
            "bodyText": html_lib.unescape(str(body_text))[:30000],
        }

    if ext == ".msg":
        import extract_msg

        m = extract_msg.Message(str(p))
        try:
            atts = [a.longFilename or a.shortFilename or "附件" for a in m.attachments]
            return {
                "docKind": "inspector",
                "inspectorType": "email",
                "canEdit": False,
                "fileInfo": fi,
                "stats": {"attachmentCount": len(atts)},
                "headers": {
                    "subject": m.subject or "(无主题)",
                    "from": m.sender or "",
                    "to": m.to or "",
                    "date": str(m.date or ""),
                },
                "attachments": atts,
                "bodyText": (m.body or "")[:30000],
            }
        finally:
            m.close()

    if ext in (".ics", ".vcf"):
        txt = p.read_text(encoding="utf-8", errors="replace")
        return {
            "docKind": "inspector",
            "inspectorType": "email",
            "canEdit": False,
            "fileInfo": fi,
            "stats": {"attachmentCount": 0},
            "headers": {
                "subject": "日历日程文件 (.ics)" if ext == ".ics" else "联系人电子名片 (.vcf)",
                "from": p.name,
                "to": "",
                "date": fi["modifiedAt"],
            },
            "attachments": [],
            "bodyText": txt[:30000],
        }

    if ext in TEXT_CODE_EXTS:
        txt = p.read_text(encoding="utf-8", errors="replace")
        line_cnt = txt.count("\n") + 1
        return {
            "docKind": "inspector",
            "inspectorType": "text",
            "canEdit": False,
            "fileInfo": fi,
            "stats": {"lineCount": line_cnt, "charCount": len(txt)},
            "headers": {
                "subject": f"{p.name}（共 {line_cnt:,} 行 · {len(txt):,} 字符）",
                "from": str(p),
                "to": "",
                "date": fi["modifiedAt"],
            },
            "attachments": [],
            "bodyText": txt[:80000],
        }

    raise ValueError(f"未识别的文件格式：{ext}")


def extract_archive_beside(file_path: str) -> Dict[str, Any]:
    src = Path(file_path).expanduser().resolve()
    out_dir = src.parent / f"{src.stem}_extracted"
    out_dir.mkdir(parents=True, exist_ok=True)
    ext = src.suffix.lower()

    if zipfile.is_zipfile(src):
        with zipfile.ZipFile(src, "r") as zf:
            # Guard against zip-slip path traversal!
            for member in zf.infolist():
                target = (out_dir / member.filename).resolve()
                if not str(target).startswith(str(out_dir.resolve())):
                    raise RuntimeError("拒绝解压：检测到压缩包内存在越界路径。")
            zf.extractall(out_dir)
    elif tarfile.is_tarfile(src):
        with tarfile.open(src, "r:*") as tf:
            for member in tf.getmembers():
                target = (out_dir / member.name).resolve()
                if not str(target).startswith(str(out_dir.resolve())):
                    raise RuntimeError("拒绝解压：检测到归档内存在越界路径。")
            tf.extractall(out_dir)
    elif ext == ".7z":
        import py7zr

        with py7zr.SevenZipFile(src, mode="r") as z7:
            z7.extractall(path=out_dir)
    else:
        raise ValueError(f"当前归档格式（{ext}）暂不支持直接解压。")

    return {"ok": True, "outputDir": str(out_dir)}
