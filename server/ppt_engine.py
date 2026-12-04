#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PowerPoint Presentation Engine (.pptx, .ppt, .odp)
Provides:
- High-fidelity 1:1 slide rendering via LibreOffice Impress + PyMuPDF (fitz) with persistent mtime cache
- Instant filmstrip JPEG thumbnails + Retina HD PNG slides
- Direct OpenXML (`ppt/slides/slideN.xml`) shape text & speaker notes extraction
- Lossless Diff-Preserving DrawingML `<a:t>` Run Surgery for editing `.pptx` slide text boxes in place
"""

from __future__ import annotations

import base64
import copy
import datetime as dt
import hashlib
import json
import os
import re
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

from lxml import etree
from studio_state import file_lock

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CJK_RE = re.compile(r"[\u4e00-\u9fff\u3400-\u4dbf\uf900-\ufaff]")


def p_tag(local: str) -> str:
    return f"{{{P_NS}}}{local}"


def a_tag(local: str) -> str:
    return f"{{{A_NS}}}{local}"


def find_soffice_cli() -> Optional[str]:
    candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.com",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.com",
        shutil.which("soffice.com"),
        shutil.which("soffice"),
        shutil.which("libreoffice"),
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/usr/bin/soffice",
        "/usr/local/bin/soffice",
        "/snap/bin/libreoffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
    ]
    return next((c for c in candidates if c and Path(c).is_file()), None)


def _write_cache_bytes(path: Path, content: bytes) -> None:
    with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as stream:
        temp = Path(stream.name)
    try:
        temp.write_bytes(content)
        os.replace(temp, path)
    finally:
        temp.unlink(missing_ok=True)


def ensure_slide_cache(
    file_path: Path, cache_root: Path, namespace: str, render: Callable[[Path, Path], dict]
) -> Path:
    st = file_path.stat()
    key_raw = f"{namespace}{file_path.resolve()}|{st.st_mtime_ns}|{st.st_size}"
    digest = hashlib.sha1(key_raw.encode("utf-8")).hexdigest()[:16]
    slot = cache_root / digest
    meta_file = slot / "meta.json"
    with file_lock(slot / ".render.lock", timeout=180):
        if (slot / "deck.pdf").is_file() and meta_file.is_file():
            try:
                meta = json.loads(meta_file.read_bytes())
                if isinstance(meta, dict) and isinstance(meta.get("slideCount"), int) and isinstance(meta.get("thumbsJpegBase64"), list):
                    return slot
            except ValueError:
                pass  # Rebuild partially written metadata left by older versions.
        meta = render(file_path, slot)
        # Metadata is the publication point after the PDF and images are complete.
        _write_cache_bytes(meta_file, json.dumps(meta, ensure_ascii=False).encode("utf-8"))
    return slot


def ensure_rendered_slides_cache(file_path: Path, cache_root: Path) -> Path:
    return ensure_slide_cache(file_path, cache_root, "", _render_presentation)


def _render_presentation(file_path: Path, slot: Path) -> dict:
    soffice = find_soffice_cli()
    if not soffice:
        raise RuntimeError("未检测到本机 LibreOffice，无法渲染幻灯片高清预览。")

    with tempfile.TemporaryDirectory(prefix="os_ppt_") as tmp_dir:
        tmp_p = Path(tmp_dir)
        profile_uri = (tmp_p / "lo_profile").resolve().as_uri()
        clean_env = os.environ.copy()
        clean_env.pop("PYTHONHOME", None)
        clean_env.pop("PYTHONPATH", None)
        cmd = [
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
        ]
        proc = subprocess.run(
            cmd,
            stdin=subprocess.DEVNULL,
            capture_output=True,
            text=True,
            timeout=90,
            env=clean_env,
            encoding="utf-8",
            errors="replace",
        )
        pdf_candidate = tmp_p / f"{file_path.stem}.pdf"
        if not pdf_candidate.is_file():
            raise RuntimeError(
                f"幻灯片转换失败（exit={proc.returncode}）：{proc.stderr.strip()[:180]}"
            )
        cached_pdf = slot / "deck.pdf"
        shutil.copy2(pdf_candidate, cached_pdf)

    import fitz  # PyMuPDF

    # CRITICAL: Silence C-level MuPDF stdout/stderr messages so MCP JSON-RPC stdout stays 100% pure!
    try:
        fitz.TOOLS.mupdf_display_errors(False)
        fitz.TOOLS.mupdf_display_warnings(False)
    except Exception:
        pass

    thumbs_b64: List[str] = []
    with fitz.open(str(slot / "deck.pdf")) as doc:
        slide_count = len(doc)
        w_pt = round(doc[0].rect.width, 1) if slide_count > 0 else 960.0
        h_pt = round(doc[0].rect.height, 1) if slide_count > 0 else 540.0
        for i, page in enumerate(doc):
            # Thumbnail (~280px wide JPEG) for instant filmstrip
            scale_thumb = 280.0 / max(1.0, page.rect.width)
            pix_t = page.get_pixmap(matrix=fitz.Matrix(scale_thumb, scale_thumb), alpha=False)
            jpg_bytes = pix_t.tobytes("jpeg", jpg_quality=76)
            thumbs_b64.append(base64.b64encode(jpg_bytes).decode("ascii"))

            # Pre-render Slide 0 HD image immediately (compact PNG or Q92 JPEG < 600 KB)
            if i == 0:
                scale_hd = 1600.0 / max(1.0, page.rect.width)
                pix_hd = page.get_pixmap(matrix=fitz.Matrix(scale_hd, scale_hd), alpha=False)
                img_b, ext_hd = _encode_hd_pixmap_compact(pix_hd)
                (slot / f"slide_0{ext_hd}").write_bytes(img_b)

    return {
        "slideCount": slide_count,
        "widthPt": w_pt,
        "heightPt": h_pt,
        "thumbsJpegBase64": thumbs_b64,
    }


def _encode_hd_pixmap_compact(pix_hd: Any) -> Tuple[bytes, str]:
    """Keep every HD slide payload < 650 KB so base64 never approaches 1 MiB RPC limits."""
    png_bytes = pix_hd.tobytes("png")
    if len(png_bytes) <= 650 * 1024:
        return png_bytes, ".png"
    jpg_bytes = pix_hd.tobytes("jpeg", jpg_quality=92)
    return jpg_bytes, ".jpg"


def read_hd_slide_png_base64(slot: Path, slide_index: int) -> str:
    # Multiple panes can request the same lazy image simultaneously. Serialize
    # that page only, and publish a whole image even if its writer is terminated.
    with file_lock(slot / f".slide_{slide_index}.lock", timeout=45):
        return _read_or_render_slide(slot, slide_index)


def _read_or_render_slide(slot: Path, slide_index: int) -> str:
    jpg_cand = slot / f"slide_{slide_index}.jpg"
    if jpg_cand.is_file():
        return base64.b64encode(jpg_cand.read_bytes()).decode("ascii")

    png_cand = slot / f"slide_{slide_index}.png"
    if png_cand.is_file():
        raw = png_cand.read_bytes()
        if len(raw) <= 600 * 1024:
            return base64.b64encode(raw).decode("ascii")
        # Auto-compact legacy oversized cached PNG (> 600 KB) to Q92 JPEG so RPC stays fast & < 1 MiB
        from PIL import Image
        import io as _io

        with Image.open(_io.BytesIO(raw)) as im:
            rgb = im.convert("RGB")
            buf = _io.BytesIO()
            rgb.save(buf, format="JPEG", quality=92)
            jpg_bytes = buf.getvalue()
        _write_cache_bytes(jpg_cand, jpg_bytes)
        try:
            png_cand.unlink()
        except OSError:
            pass
        return base64.b64encode(jpg_bytes).decode("ascii")

    import fitz

    try:
        fitz.TOOLS.mupdf_display_errors(False)
        fitz.TOOLS.mupdf_display_warnings(False)
    except Exception:
        pass

    with fitz.open(str(slot / "deck.pdf")) as doc:
        if not (0 <= slide_index < len(doc)):
            raise ValueError(f"幻灯片页码超出范围：{slide_index}")
        page = doc[slide_index]
        scale_hd = 1600.0 / max(1.0, page.rect.width)
        pix_hd = page.get_pixmap(matrix=fitz.Matrix(scale_hd, scale_hd), alpha=False)
        img_bytes, ext = _encode_hd_pixmap_compact(pix_hd)
        _write_cache_bytes(slot / f"slide_{slide_index}{ext}", img_bytes)
        return base64.b64encode(img_bytes).decode("ascii")


def _ordered_slide_xml_names(zf: zipfile.ZipFile) -> List[str]:
    """Order `ppt/slides/slideN.xml` according to `ppt/presentation.xml` + `_rels`."""
    names = [
        n
        for n in zf.namelist()
        if re.match(r"^ppt/slides/slide\d+\.xml$", n)
    ]
    try:
        pres_root = etree.fromstring(zf.read("ppt/presentation.xml"))
        rels_root = etree.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
        rid_map: Dict[str, str] = {}
        for rel in rels_root:
            rid = rel.get("Id", "")
            target = rel.get("Target", "").lstrip("/")
            if not target.startswith("ppt/"):
                target = "ppt/" + target
            rid_map[rid] = target
        ordered = []
        sld_id_lst = pres_root.find(p_tag("sldIdLst"))
        if sld_id_lst is not None:
            for sld_id in sld_id_lst.findall(p_tag("sldId")):
                rid = sld_id.get(f"{{{R_NS}}}id", "")
                if rid in rid_map and rid_map[rid] in names:
                    ordered.append(rid_map[rid])
        if ordered:
            return ordered
    except Exception:
        pass
    return sorted(names, key=lambda s: int(re.search(r"(\d+)", s).group(1)))


def extract_pptx_structure(file_path: Path) -> List[Dict[str, Any]]:
    """Extract editable text shapes, titles, and speaker notes from .pptx."""
    if file_path.suffix.lower() != ".pptx":
        return []
    slides_info: List[Dict[str, Any]] = []
    with zipfile.ZipFile(file_path, "r") as zf:
        slide_files = _ordered_slide_xml_names(zf)
        all_names = set(zf.namelist())
        for s_idx, s_xml_name in enumerate(slide_files):
            root = etree.fromstring(zf.read(s_xml_name))
            shapes_out: List[Dict[str, Any]] = []
            slide_title = ""

            # Walk all shapes (<p:sp>) inside slide
            sp_elements = root.findall(f".//{p_tag('sp')}")
            for sp_idx, sp in enumerate(sp_elements):
                nv = sp.find(f"{p_tag('nvSpPr')}/{p_tag('cNvPr')}")
                sp_name = (nv.get("name", f"文本框 {sp_idx + 1}") if nv is not None else f"文本框 {sp_idx + 1}")
                tx_body = sp.find(p_tag("txBody"))
                if tx_body is None:
                    continue
                paras = tx_body.findall(a_tag("p"))
                para_items = []
                for p_idx, ap in enumerate(paras):
                    txt = "".join((t.text or "") for t in ap.findall(f".//{a_tag('t')}"))
                    if txt.strip():
                        if not slide_title and ("Title" in sp_name or "标题" in sp_name or len(shapes_out) == 0):
                            slide_title = txt.strip()[:48]
                        para_items.append(
                            {
                                "nodeId": f"s:{s_idx}:sp:{sp_idx}:p:{p_idx}",
                                "text": txt,
                            }
                        )
                if para_items:
                    shapes_out.append(
                        {
                            "shapeName": sp_name,
                            "paragraphs": para_items,
                        }
                    )

            # Speaker notes check via slide rels
            notes_text = ""
            slide_base = Path(s_xml_name).name
            rels_path = f"ppt/slides/_rels/{slide_base}.rels"
            if rels_path in all_names:
                try:
                    r_root = etree.fromstring(zf.read(rels_path))
                    for rel in r_root:
                        if "notesSlide" in rel.get("Type", ""):
                            tgt = rel.get("Target", "")
                            norm_tgt = os.path.normpath(os.path.join("ppt/slides", tgt)).replace("\\", "/")
                            if norm_tgt in all_names:
                                n_root = etree.fromstring(zf.read(norm_tgt))
                                n_paras = []
                                for np in n_root.findall(f".//{a_tag('p')}"):
                                    nt = "".join((t.text or "") for t in np.findall(f".//{a_tag('t')}")).strip()
                                    if nt and not nt.isdigit():
                                        n_paras.append(nt)
                                notes_text = "\n".join(n_paras)
                except Exception:
                    pass

            slides_info.append(
                {
                    "slideIndex": s_idx,
                    "xmlPath": s_xml_name,
                    "title": slide_title or f"第 {s_idx + 1} 页幻灯片",
                    "shapes": shapes_out,
                    "notes": notes_text,
                }
            )
    return slides_info


def analyze_presentation(file_path: str, cache_root: Path) -> Dict[str, Any]:
    p = Path(file_path).expanduser().resolve()
    if not p.is_file():
        raise FileNotFoundError(f"找不到演示文稿：{p}")

    ext = p.suffix.lower()
    st = p.stat()
    slot = ensure_rendered_slides_cache(p, cache_root)
    meta = json.loads((slot / "meta.json").read_text(encoding="utf-8"))
    slides_struct = extract_pptx_structure(p) if ext == ".pptx" else []

    all_texts: List[str] = []
    for s in slides_struct:
        for sh in s["shapes"]:
            for pa in sh["paragraphs"]:
                all_texts.append(pa["text"])
        if s["notes"]:
            all_texts.append(s["notes"])
    joined = "\n".join(all_texts)
    cjk_cnt = len(CJK_RE.findall(joined))
    first_hd = read_hd_slide_png_base64(slot, 0) if meta["slideCount"] > 0 else ""

    # Keep thumbnails capped to first 80 slides so bundle JSON never exceeds 1 MiB on 200-slide decks
    slides_list = []
    for idx in range(meta["slideCount"]):
        st_item = slides_struct[idx] if idx < len(slides_struct) else None
        thumb_b64 = (
            meta["thumbsJpegBase64"][idx]
            if (idx < 80 and idx < len(meta["thumbsJpegBase64"]))
            else ""
        )
        slides_list.append(
            {
                "slideIndex": idx,
                "title": st_item["title"] if st_item else f"第 {idx + 1} 页",
                "thumbJpegBase64": thumb_b64,
                "shapes": st_item["shapes"] if st_item else [],
                "notes": st_item["notes"] if st_item else "",
            }
        )

    return {
        "docKind": "ppt",
        "canEdit": ext == ".pptx",
        "fileInfo": {
            "path": str(p),
            "name": p.name,
            "parentDir": str(p.parent),
            "sizeBytes": st.st_size,
            "mtimeNs": st.st_mtime_ns,
            "modifiedAt": dt.datetime.fromtimestamp(st.st_mtime).strftime(
                "%Y-%m-%d %H:%M:%S"
            ),
            "ext": ext,
        },
        "stats": {
            "slideCount": meta["slideCount"],
            "widthPt": meta["widthPt"],
            "heightPt": meta["heightPt"],
            "cjkHanTotal": cjk_cnt,
            "charsTotal": len(re.sub(r"\s+", "", joined)),
            "editableTextBlocks": sum(
                len(sh["paragraphs"]) for s in slides_struct for sh in s["shapes"]
            ),
        },
        "slides": slides_list,
        "initialSlideIndex": 0,
    }


def _lossless_update_drawingml_paragraph(ap_el: etree._Element, new_text: str) -> bool:
    t_nodes = ap_el.findall(f".//{a_tag('t')}")
    old_text = "".join((t.text or "") for t in t_nodes)
    if old_text == new_text:
        return False
    if not t_nodes:
        ar = etree.SubElement(ap_el, a_tag("r"))
        at = etree.SubElement(ar, a_tag("t"))
        at.text = new_text
        return True

    # Prefix/suffix Diff-Preserving Run Surgery on <a:t>
    prefix = 0
    min_l = min(len(old_text), len(new_text))
    while prefix < min_l and old_text[prefix] == new_text[prefix]:
        prefix += 1
    suffix = 0
    max_s = min(len(old_text) - prefix, len(new_text) - prefix)
    while (
        suffix < max_s
        and old_text[len(old_text) - 1 - suffix] == new_text[len(new_text) - 1 - suffix]
    ):
        suffix += 1

    start = prefix
    end = len(old_text) - suffix
    inserted = new_text[prefix : len(new_text) - suffix]

    spans = []
    pos = 0
    for t_el in t_nodes:
        tx = t_el.text or ""
        spans.append((pos, pos + len(tx), t_el))
        pos += len(tx)

    anchor_idx = 0
    for i, (a, b, _) in enumerate(spans):
        if (start < end and a < end and b > start) or (start == end and a <= start <= b):
            anchor_idx = i
            break

    for i, (a, b, t_el) in enumerate(spans):
        orig = t_el.text or ""
        ln = len(orig)
        cs = max(0, min(ln, start - a))
        ce = max(0, min(ln, end - a))
        t_el.text = (orig[:cs] + inserted + orig[ce:]) if i == anchor_idx else (orig[:cs] + orig[ce:])
    return True


def edit_pptx_nodes(
    file_path: str,
    updates: List[Dict[str, str]],
    push_undo_cb: Callable[[str, str], None],
    atomic_replace_cb: Callable[[Path, Path, bool], None],
) -> Dict[str, Any]:
    p = Path(file_path).expanduser().resolve()
    if p.suffix.lower() != ".pptx":
        raise ValueError("仅支持对 .pptx 格式幻灯片执行无损原位文字快改。")
    if not updates:
        return {"changed": False, "updatedCount": 0}

    modified_xmls: Dict[str, bytes] = {}
    touched_slides: List[int] = []

    with zipfile.ZipFile(p, "r") as zin:
        slide_files = _ordered_slide_xml_names(zin)
        trees: Dict[str, etree._Element] = {}
        changed_cnt = 0

        for u in updates:
            nid = u["node_id"]
            new_txt = u["new_text"]
            m = re.match(r"^s:(\d+):sp:(\d+):p:(\d+)$", nid)
            if not m:
                raise ValueError(f"无效的幻灯片节点 ID：{nid}")
            si, spi, pi = (int(x) for x in m.groups())
            if not (0 <= si < len(slide_files)):
                raise ValueError(f"幻灯片索引超出范围：{si}")
            xml_name = slide_files[si]
            if xml_name not in trees:
                trees[xml_name] = etree.fromstring(zin.read(xml_name))
            sp_list = trees[xml_name].findall(f".//{p_tag('sp')}")
            tx_body = sp_list[spi].find(p_tag("txBody"))
            ap = tx_body.findall(a_tag("p"))[pi]
            if _lossless_update_drawingml_paragraph(ap, new_txt):
                changed_cnt += 1
                if si not in touched_slides:
                    touched_slides.append(si)

        if changed_cnt == 0:
            return {"changed": False, "updatedCount": 0, "summary": "内容未变更"}

        for xml_name, root in trees.items():
            modified_xmls[xml_name] = etree.tostring(
                root, xml_declaration=True, encoding="UTF-8", standalone=True
            )

        summary = f"修改第 {', '.join(str(s + 1) for s in touched_slides)} 页幻灯片文字"
        push_undo_cb(str(p), summary)

        fd, tmp_name = tempfile.mkstemp(
            prefix=".office_studio_", suffix=".pptx", dir=str(p.parent)
        )
        os.close(fd)
        tmp_p = Path(tmp_name)
        with zipfile.ZipFile(tmp_p, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename in modified_xmls:
                    zout.writestr(item, modified_xmls[item.filename])
                else:
                    zout.writestr(item, zin.read(item.filename))

    try:
        atomic_replace_cb(tmp_p, p, False)
    finally:
        if tmp_p.exists():
            try:
                tmp_p.unlink()
            except OSError:
                pass

    return {
        "changed": True,
        "updatedCount": changed_cnt,
        "touchedSlides": touched_slides,
        "summary": summary,
    }
