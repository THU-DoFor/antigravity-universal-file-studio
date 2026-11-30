#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Excel & Delimited Spreadsheet Engine (.xlsx, .xlsm, .xls, .csv, .tsv)
Provides:
- Multi-sheet metadata, merged cell geometry, column widths, formula + display value inspection
- Summary numeric statistics
- Lossless cell editing for .xlsx/.xlsm (via openpyxl preserving formulas, charts & styles) and .csv/.tsv
"""

from __future__ import annotations

import csv
import datetime as dt
import io
import os
import tempfile
import time
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple


def col_idx_to_letter(idx0: int) -> str:
    """0 -> A, 25 -> Z, 26 -> AA."""
    res = ""
    n = idx0 + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res


def format_cell_display(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, bool):
        return "TRUE" if val else "FALSE"
    if isinstance(val, dt.datetime):
        if val.hour == 0 and val.minute == 0 and val.second == 0:
            return val.strftime("%Y-%m-%d")
        return val.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(val, dt.date):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, dt.time):
        return val.strftime("%H:%M:%S")
    if isinstance(val, float):
        if val.is_integer():
            return str(int(val))
        # Avoid binary float representation artifacts like 0.30000000000000004
        return f"{val:.10g}"
    return str(val)


def detect_csv_encoding(p: Path) -> str:
    raw = p.read_bytes()[:65536]
    if raw.startswith(b"\xef\xbb\xbf"):
        return "utf-8-sig"
    try:
        raw.decode("utf-8")
        return "utf-8"
    except UnicodeDecodeError:
        return "gb18030"


def analyze_excel_or_csv(
    file_path: str,
    sheet_name: Optional[str] = None,
    max_rows: int = 400,
    max_cols: int = 52,
) -> Dict[str, Any]:
    p = Path(file_path).expanduser().resolve()
    if not p.is_file():
        raise FileNotFoundError(f"找不到表格文件：{p}")

    ext = p.suffix.lower()
    st = p.stat()
    file_info = {
        "path": str(p),
        "name": p.name,
        "parentDir": str(p.parent),
        "sizeBytes": st.st_size,
        "mtimeNs": st.st_mtime_ns,
        "modifiedAt": dt.datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
        "ext": ext,
    }

    if ext in (".csv", ".tsv"):
        return _analyze_delimited(p, file_info, max_rows=max_rows, max_cols=max_cols)
    if ext == ".xls":
        return _analyze_legacy_xls(
            p, file_info, sheet_name=sheet_name, max_rows=max_rows, max_cols=max_cols
        )
    return _analyze_xlsx(
        p, file_info, sheet_name=sheet_name, max_rows=max_rows, max_cols=max_cols
    )


def _analyze_delimited(
    p: Path, file_info: Dict[str, Any], max_rows: int, max_cols: int
) -> Dict[str, Any]:
    enc = detect_csv_encoding(p)
    delim = "\t" if p.suffix.lower() == ".tsv" else ","
    all_rows: List[List[str]] = []
    with p.open("r", encoding=enc, newline="", errors="replace") as f:
        reader = csv.reader(f, delimiter=delim)
        for row in reader:
            all_rows.append(row)

    total_rows = len(all_rows)
    total_cols = max((len(r) for r in all_rows), default=0)
    shown_rows = min(total_rows, max_rows)
    shown_cols = min(total_cols, max_cols)

    non_empty = 0
    numeric_cnt = 0
    grid: List[List[Dict[str, Any]]] = []
    for r_idx in range(shown_rows):
        src_r = all_rows[r_idx]
        out_r: List[Dict[str, Any]] = []
        for c_idx in range(shown_cols):
            txt = src_r[c_idx] if c_idx < len(src_r) else ""
            cell: Dict[str, Any] = {"v": txt, "raw": txt}
            if txt.strip():
                non_empty += 1
                try:
                    num = float(txt.replace(",", ""))
                    cell["num"] = num
                    numeric_cnt += 1
                except ValueError:
                    pass
            if r_idx == 0:
                cell["s"] = {"b": True}
            out_r.append(cell)
        grid.append(out_r)

    col_headers = [col_idx_to_letter(i) for i in range(shown_cols)]
    return {
        "docKind": "excel",
        "canEdit": True,
        "fileInfo": file_info,
        "sheetNames": [p.stem],
        "activeSheet": p.stem,
        "stats": {
            "sheetCount": 1,
            "totalRows": total_rows,
            "totalCols": total_cols,
            "shownRows": shown_rows,
            "shownCols": shown_cols,
            "nonEmptyCells": non_empty,
            "numericCells": numeric_cnt,
            "formulaCells": 0,
            "encoding": enc.upper(),
        },
        "sheetData": {
            "colHeaders": col_headers,
            "colWidths": [120] * shown_cols,
            "mergedRanges": [],
            "rows": grid,
        },
    }


def _extract_rgb_hex(fill: Any) -> Optional[str]:
    try:
        if not fill or fill.fill_type != "solid":
            return None
        fg = fill.fgColor
        if fg and fg.type == "rgb" and fg.rgb and isinstance(fg.rgb, str):
            rgb = fg.rgb
            if len(rgb) == 8:
                alpha = rgb[:2]
                hex6 = rgb[2:]
                if alpha == "00" or hex6 in ("000000", "FFFFFF"):
                    return None
                return f"#{hex6}"
            if len(rgb) == 6 and rgb not in ("000000", "FFFFFF"):
                return f"#{rgb}"
    except Exception:
        pass
    return None


def _analyze_xlsx(
    p: Path,
    file_info: Dict[str, Any],
    sheet_name: Optional[str],
    max_rows: int,
    max_cols: int,
) -> Dict[str, Any]:
    import openpyxl

    # Read into memory buffer so openpyxl never holds an open Windows file lock on disk!
    raw_bytes = p.read_bytes()
    wb_f = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=False)
    wb_v = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)
    try:
        sheet_names = list(wb_f.sheetnames)
        chosen = (
            sheet_name
            if (sheet_name and sheet_name in sheet_names)
            else wb_f.active.title
        )
        ws_f = wb_f[chosen]
        ws_v = wb_v[chosen]

        # Determine effective used bounds (ignoring trailing empty styled rows)
        raw_max_r = min(ws_f.max_row or 0, 5000)
        raw_max_c = min(ws_f.max_column or 0, 200)
        eff_r = 0
        eff_c = 0
        non_empty = 0
        numeric_cnt = 0
        formula_cnt = 0

        for r in range(1, raw_max_r + 1):
            for c in range(1, raw_max_c + 1):
                fv = ws_f.cell(r, c).value
                if fv is not None and str(fv) != "":
                    eff_r = max(eff_r, r)
                    eff_c = max(eff_c, c)
                    non_empty += 1
                    if isinstance(fv, str) and fv.startswith("="):
                        formula_cnt += 1
                    vv = ws_v.cell(r, c).value
                    if isinstance(vv, (int, float)) and not isinstance(vv, bool):
                        numeric_cnt += 1

        # Include merged ranges within effective bounds
        merged_list: List[Dict[str, int]] = []
        skip_coords: set[Tuple[int, int]] = set()
        for rng in ws_f.merged_cells.ranges:
            r1, c1, r2, c2 = rng.min_row - 1, rng.min_col - 1, rng.max_row - 1, rng.max_col - 1
            eff_r = max(eff_r, r2 + 1)
            eff_c = max(eff_c, c2 + 1)
            if r1 < max_rows and c1 < max_cols:
                r2_clamped = min(r2, max_rows - 1)
                c2_clamped = min(c2, max_cols - 1)
                merged_list.append(
                    {
                        "r": r1,
                        "c": c1,
                        "rowspan": r2_clamped - r1 + 1,
                        "colspan": c2_clamped - c1 + 1,
                    }
                )
                for mr in range(r1, r2_clamped + 1):
                    for mc in range(c1, c2_clamped + 1):
                        if (mr, mc) != (r1, c1):
                            skip_coords.add((mr, mc))

        eff_r = max(eff_r, 1)
        eff_c = max(eff_c, 1)
        shown_rows = min(eff_r, max_rows)
        shown_cols = min(eff_c, max_cols)

        col_headers = [col_idx_to_letter(i) for i in range(shown_cols)]
        col_widths: List[int] = []
        for i in range(shown_cols):
            letter = col_headers[i]
            dim = ws_f.column_dimensions.get(letter)
            w_chars = dim.width if (dim and dim.width) else 13
            col_widths.append(max(72, min(320, int(w_chars * 8.5))))

        grid: List[List[Dict[str, Any]]] = []
        for r0 in range(shown_rows):
            row_cells: List[Dict[str, Any]] = []
            for c0 in range(shown_cols):
                if (r0, c0) in skip_coords:
                    row_cells.append({"mergedSkip": True, "v": "", "raw": ""})
                    continue
                cf = ws_f.cell(r0 + 1, c0 + 1)
                cv = ws_v.cell(r0 + 1, c0 + 1)
                f_val = cf.value
                v_val = cv.value
                is_formula = isinstance(f_val, str) and f_val.startswith("=")
                display_val = (
                    format_cell_display(v_val)
                    if (v_val is not None or not is_formula)
                    else f_val
                )
                raw_str = f_val if is_formula else format_cell_display(f_val)

                cell_obj: Dict[str, Any] = {
                    "v": display_val,
                    "raw": raw_str,
                }
                if is_formula:
                    cell_obj["f"] = True
                if isinstance(v_val, (int, float)) and not isinstance(v_val, bool):
                    cell_obj["num"] = float(v_val)
                elif isinstance(f_val, (int, float)) and not isinstance(f_val, bool):
                    cell_obj["num"] = float(f_val)

                # Compact style descriptor
                style: Dict[str, Any] = {}
                if cf.font:
                    if cf.font.bold:
                        style["b"] = True
                    if cf.font.italic:
                        style["i"] = True
                if cf.alignment and cf.alignment.horizontal in ("center", "right", "left"):
                    style["align"] = cf.alignment.horizontal
                bg = _extract_rgb_hex(cf.fill)
                if bg:
                    style["bg"] = bg
                if style:
                    cell_obj["s"] = style
                row_cells.append(cell_obj)
            grid.append(row_cells)

        return {
            "docKind": "excel",
            "canEdit": True,
            "fileInfo": file_info,
            "sheetNames": sheet_names,
            "activeSheet": chosen,
            "stats": {
                "sheetCount": len(sheet_names),
                "totalRows": ws_f.max_row if eff_r == 5000 else eff_r,
                "totalCols": eff_c,
                "shownRows": shown_rows,
                "shownCols": shown_cols,
                "nonEmptyCells": non_empty,
                "numericCells": numeric_cnt,
                "formulaCells": formula_cnt,
            },
            "sheetData": {
                "colHeaders": col_headers,
                "colWidths": col_widths,
                "mergedRanges": merged_list,
                "rows": grid,
            },
        }
    finally:
        wb_f.close()
        wb_v.close()


def _analyze_legacy_xls(
    p: Path,
    file_info: Dict[str, Any],
    sheet_name: Optional[str],
    max_rows: int,
    max_cols: int,
) -> Dict[str, Any]:
    import xlrd

    book = xlrd.open_workbook(str(p))
    sheet_names = book.sheet_names()
    chosen = sheet_name if (sheet_name and sheet_name in sheet_names) else sheet_names[0]
    sh = book.sheet_by_name(chosen)

    total_rows = sh.nrows
    total_cols = sh.ncols
    shown_rows = min(total_rows, max_rows)
    shown_cols = min(total_cols, max_cols)

    non_empty = 0
    numeric_cnt = 0
    grid: List[List[Dict[str, Any]]] = []
    for r0 in range(shown_rows):
        row_cells: List[Dict[str, Any]] = []
        for c0 in range(shown_cols):
            c = sh.cell(r0, c0)
            val = c.value
            disp = ""
            num_val: Optional[float] = None
            if c.ctype == xlrd.XL_CELL_EMPTY:
                disp = ""
            elif c.ctype == xlrd.XL_CELL_DATE:
                try:
                    dt_tuple = xlrd.xldate_as_tuple(val, book.datemode)
                    disp = f"{dt_tuple[0]:04d}-{dt_tuple[1]:02d}-{dt_tuple[2]:02d}"
                except Exception:
                    disp = str(val)
            elif c.ctype == xlrd.XL_CELL_NUMBER:
                num_val = float(val)
                disp = format_cell_display(num_val)
                numeric_cnt += 1
            elif c.ctype == xlrd.XL_CELL_BOOLEAN:
                disp = "TRUE" if val else "FALSE"
            else:
                disp = str(val)

            if disp.strip():
                non_empty += 1
            obj: Dict[str, Any] = {"v": disp, "raw": disp}
            if num_val is not None:
                obj["num"] = num_val
            if r0 == 0:
                obj["s"] = {"b": True}
            row_cells.append(obj)
        grid.append(row_cells)

    return {
        "docKind": "excel",
        "canEdit": False,
        "legacyUpgradeExt": ".xlsx",
        "fileInfo": file_info,
        "sheetNames": sheet_names,
        "activeSheet": chosen,
        "stats": {
            "sheetCount": len(sheet_names),
            "totalRows": total_rows,
            "totalCols": total_cols,
            "shownRows": shown_rows,
            "shownCols": shown_cols,
            "nonEmptyCells": non_empty,
            "numericCells": numeric_cnt,
            "formulaCells": 0,
        },
        "sheetData": {
            "colHeaders": [col_idx_to_letter(i) for i in range(shown_cols)],
            "colWidths": [120] * shown_cols,
            "mergedRanges": [],
            "rows": grid,
        },
    }


def _parse_typed_cell_input(raw_input: str) -> Any:
    if raw_input == "":
        return None
    if raw_input.startswith("="):
        return raw_input
    if raw_input.upper() in ("TRUE", "FALSE"):
        return raw_input.upper() == "TRUE"
    # Numeric check (avoid stripping leading zeros like '010087' zip/student IDs!)
    stripped = raw_input.strip()
    if stripped and not (len(stripped) > 1 and stripped[0] == "0" and stripped[1].isdigit()):
        try:
            if "." not in stripped and "e" not in stripped.lower():
                return int(stripped)
            return float(stripped)
        except ValueError:
            pass
    return raw_input


def edit_spreadsheet_cells(
    file_path: str,
    sheet_name: Optional[str],
    updates: List[Dict[str, Any]],
    push_undo_cb: Callable[[str, str], None],
    atomic_replace_cb: Callable[[Path, Path, bool], None],
) -> Dict[str, Any]:
    p = Path(file_path).expanduser().resolve()
    ext = p.suffix.lower()
    if not updates:
        return {"changed": False, "updatedCount": 0, "summary": "无变更"}

    if ext in (".xlsx", ".xlsm"):
        import openpyxl

        keep_vba = ext == ".xlsm"
        wb = openpyxl.load_workbook(io.BytesIO(p.read_bytes()), keep_vba=keep_vba)
        try:
            chosen = (
                sheet_name
                if (sheet_name and sheet_name in wb.sheetnames)
                else wb.active.title
            )
            ws = wb[chosen]
            coords_desc: List[str] = []
            for u in updates:
                r0 = int(u["row"])
                c0 = int(u["col"])
                new_val = _parse_typed_cell_input(str(u.get("value", "")))
                ws.cell(r0 + 1, c0 + 1).value = new_val
                coords_desc.append(f"{col_idx_to_letter(c0)}{r0 + 1}")

            summary = f"修改工作表「{chosen}」单元格 {', '.join(coords_desc[:4])}"
            push_undo_cb(str(p), summary)

            fd, tmp_name = tempfile.mkstemp(
                prefix=".office_studio_", suffix=ext, dir=str(p.parent)
            )
            os.close(fd)
            tmp_p = Path(tmp_name)
            wb.save(str(tmp_p))
        finally:
            wb.close()

        try:
            atomic_replace_cb(tmp_p, p, False)
        finally:
            if tmp_p.exists():
                try:
                    tmp_p.unlink()
                except OSError:
                    pass
        return {"changed": True, "updatedCount": len(updates), "summary": summary}

    if ext in (".csv", ".tsv"):
        enc = detect_csv_encoding(p)
        delim = "\t" if ext == ".tsv" else ","
        rows: List[List[str]] = []
        with p.open("r", encoding=enc, newline="", errors="replace") as f:
            for r in csv.reader(f, delimiter=delim):
                rows.append(list(r))

        coords_desc = []
        for u in updates:
            r0 = int(u["row"])
            c0 = int(u["col"])
            val_str = str(u.get("value", ""))
            while len(rows) <= r0:
                rows.append([])
            while len(rows[r0]) <= c0:
                rows[r0].append("")
            rows[r0][c0] = val_str
            coords_desc.append(f"{col_idx_to_letter(c0)}{r0 + 1}")

        summary = f"修改表格单元格 {', '.join(coords_desc[:4])}"
        push_undo_cb(str(p), summary)

        fd, tmp_name = tempfile.mkstemp(
            prefix=".office_studio_", suffix=ext, dir=str(p.parent)
        )
        os.close(fd)
        tmp_p = Path(tmp_name)
        try:
            with tmp_p.open("w", encoding=enc, newline="") as f:
                writer = csv.writer(f, delimiter=delim)
                writer.writerows(rows)
            atomic_replace_cb(tmp_p, p, False)
        finally:
            if tmp_p.exists():
                try:
                    tmp_p.unlink()
                except OSError:
                    pass
        return {"changed": True, "updatedCount": len(updates), "summary": summary}

    raise ValueError(f"当前格式（{ext}）不支持直接原位写回，请先转换为 .xlsx 格式。")
