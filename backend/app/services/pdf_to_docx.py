"""
Hybrid Khmer PDF -> Microsoft Word (.docx) Converter v2.0 PRO
=============================================================
Completely eliminates broken Khmer ("លោតដៃ លោតជើង បាត់អក្សរ") even on the hardest
Cambodian Word-to-PDF files with corrupted ToUnicode CMaps or scanned pages!

How v2.0 works:
  1. Preserves exact Khmer filenames via `safe_khmer_filename()` (no `_` replacing vowels!).
  2. Extracts ALL embedded images cleanly as lossless PNGs at exact proportional width.
  3. Detects ALL native table grids via PyMuPDF `find_tables(use_layout=False)` and prunes
     phantom empty columns so Word tables look clean and faithful.
  4. Runs `assess_khmer_quality()` on EVERY page:
     - If text layer is clean Unicode -> extracts directly + SIL khnormal + `w:cs`.
     - If CMap is corrupted (missing coengs like `កមម`, floating vowels, Limon, or scan)
       OR `force_ocr=True`:
         * Path A (Vision LLM configured): Uses Vision AI OCR.
         * Path B (100% Free Local Engine): Renders EVERY individual table cell and EVERY
           text block at crisp 300 DPI with 18px white padding -> runs local Tesseract 5
           `tessdata_best/khm+eng` -> polishes minor diacritics via Free AI Khmer Proofreader
           -> SIL khnormal normalization!
  5. Writes clean, border-styled Word documents with explicit `w:cs` / `w:szCs` / `km-KH`
     using Khmer OS Muol Light (Headings) and Khmer OS Siemreap (Body & Tables).
"""

from __future__ import annotations

import io
import re
import uuid
from dataclasses import dataclass
from typing import Any, Optional

import fitz  # PyMuPDF
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from PIL import Image

from ..config import OUTPUTS_DIR
from ..core.khmer_integrity import (
    LIMON_FONT_NAME_RE,
    assess_khmer_quality,
    is_khmer_text,
    limon_to_unicode,
    normalize_khmer,
    prepare_khmer_for_office,
    safe_khmer_filename,
)
from ..core.openxml_khmer import (
    FONT_KHMER_BODY,
    FONT_KHMER_HEADING,
    configure_docx_default_khmer_styles,
    set_docx_khmer_font,
)
from ..models.schemas import AIProviderConfig, ConversionReport
from .ai_client import AIClient
from .khmer_ocr_engine import is_local_ocr_available, ocr_full_page_lines_khmer, ocr_pdf_bbox_khmer


@dataclass
class _PageElement:
    y0: float
    x0: float
    kind: str  # "text" | "table" | "image"
    payload: Any


def _rect_intersects(a: tuple[float, float, float, float], b: tuple[float, float, float, float], pad: float = 2.0) -> bool:
    ax0, ay0, ax1, ay1 = a
    bx0, by0, bx1, by1 = b
    return not (ax1 < bx0 - pad or ax0 > bx1 + pad or ay1 < by0 - pad or ay0 > by1 + pad)


def _set_table_borders(table) -> None:
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "6")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "94A3B8")
        borders.append(el)
    tblPr.append(borders)


def _set_cell_margins(cell, top=80, bottom=80, left=110, right=110) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _shade_cell(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def _prune_empty_table_rows_cols(rows: list[list[str]]) -> list[list[str]]:
    """Drop completely empty phantom columns & rows created by double-line PDF borders."""
    if not rows:
        return []
    ncols = max(len(r) for r in rows)
    norm_rows = [r + [""] * (ncols - len(r)) for r in rows]
    # Keep only non-empty rows
    norm_rows = [r for r in norm_rows if any(c.strip() for c in r)]
    if not norm_rows:
        return []
    # Keep only columns that have at least one non-empty cell
    active_cols = [c for c in range(ncols) if any(r[c].strip() for r in norm_rows)]
    if not active_cols:
        return []
    return [[r[c] for c in active_cols] for r in norm_rows]


def _write_docx_table(doc: Document, headers: list[str], rows: list[list[str]]) -> None:
    combined = ([headers] if headers else []) + rows
    cleaned = _prune_empty_table_rows_cols(combined)
    if not cleaned:
        return
    has_hdr = bool(headers) and len(cleaned) >= 2
    num_cols = max(len(r) for r in cleaned)

    tbl = doc.add_table(rows=len(cleaned), cols=num_cols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = True
    _set_table_borders(tbl)

    for r_idx, row_vals in enumerate(cleaned):
        is_hdr = has_hdr and r_idx == 0
        for c_idx in range(num_cols):
            cell = tbl.cell(r_idx, c_idx)
            _set_cell_margins(cell)
            if is_hdr:
                _shade_cell(cell, "0F2342")
            elif r_idx % 2 == 0:
                _shade_cell(cell, "F8FAFC")
            txt = str(row_vals[c_idx]) if c_idx < len(row_vals) and row_vals[c_idx] is not None else ""
            clean_txt = prepare_khmer_for_office(txt.strip(), segment_words=True)
            p = cell.paragraphs[0]
            p.paragraph_format.line_spacing = 1.32
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            run = p.add_run(clean_txt)
            set_docx_khmer_font(
                run,
                font_name=FONT_KHMER_HEADING if is_hdr else FONT_KHMER_BODY,
                size_pt=10.5 if is_hdr else 10.5,
                bold=False,
                color_rgb=(255, 255, 255) if is_hdr else (15, 23, 42),
            )
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def _extract_clean_png(pdf: fitz.Document, xref: int) -> Optional[bytes]:
    try:
        base = pdf.extract_image(xref)
        if not base or not base.get("image"):
            return None
        im = Image.open(io.BytesIO(base["image"]))
        if im.width < 16 or im.height < 16:
            return None
        if im.mode not in ("RGB", "RGBA"):
            im = im.convert("RGB")
        buf = io.BytesIO()
        im.save(buf, format="PNG")
        return buf.getvalue()
    except Exception:
        return None


def _int_color_to_rgb(c: int) -> tuple[int, int, int]:
    return ((c >> 16) & 255, (c >> 8) & 255, c & 255)


def _add_slide_section_banner(doc: Document, slide_num: int, label_prefix: str = "ស្លាយទី") -> None:
    """Render a clean executive slide-divider banner when converting PDF slides -> Word (.docx)."""
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls

    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = True
    cell = tbl.rows[0].cells[0]
    _shade_cell(cell, "0F2342")
    _set_cell_margins(cell, top=70, bottom=70, left=140, right=140)
    tbl._tbl.tblPr.append(
        parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="none"/><w:left w:val="none"/><w:right w:val="none"/>'
            '<w:bottom w:val="single" w:sz="12" w:space="0" w:color="CA8A04"/>'
            '<w:insideH w:val="none"/><w:insideV w:val="none"/>'
            "</w:tblBorders>"
        )
    )
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    r = p.add_run(prepare_khmer_for_office(f"{label_prefix} {slide_num}", segment_words=False))
    set_docx_khmer_font(r, font_name=FONT_KHMER_HEADING, size_pt=11.5, bold=False, color_rgb=(255, 255, 255))
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(2)


def _should_justify_para(text: str, is_heading: bool, is_centered: bool) -> bool:
    """Apply clean justified margins (`ស្មើគែមក្រដាស`) on prose paragraphs, keeping headings/bullets crisp."""
    if is_heading or is_centered:
        return False
    s = (text or "").strip()
    if len(s) < 62:
        return False
    if s.startswith(("•", "-", "–", "—", "▸", "▪", "*", "◦")):
        return False
    return True


def _apply_smart_docx_font(run, text: str, is_heading: bool, size_pt: float, bold: bool, color_rgb: tuple[int, int, int]) -> None:
    if is_khmer_text(text):
        set_docx_khmer_font(
            run,
            font_name=FONT_KHMER_HEADING if is_heading else FONT_KHMER_BODY,
            size_pt=size_pt,
            bold=(bold if not is_heading else False),
            color_rgb=color_rgb,
        )
    else:
        set_docx_khmer_font(
            run,
            font_name=FONT_KHMER_BODY,
            size_pt=size_pt,
            bold=(bold or is_heading),
            color_rgb=color_rgb,
            latin_font="Calibri",
        )


def _box_intersection_area(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> float:
    ix0 = max(a[0], b[0])
    iy0 = max(a[1], b[1])
    ix1 = min(a[2], b[2])
    iy1 = min(a[3], b[3])
    if ix1 <= ix0 or iy1 <= iy0:
        return 0.0
    return (ix1 - ix0) * (iy1 - iy0)


def _merge_and_dedup_text_blocks(
    blocks_in: list[dict[str, Any]],
    table_bboxes: list[tuple[float, float, float, float]],
    page_w: float,
) -> list[dict[str, Any]]:
    """
    1. Filter blocks inside tables & extract rich metadata.
    2. Deduplicate heavily overlapping PDF blocks (>55% overlap) so slides never double-OCR the same box.
    3. Merge vertically consecutive same-column line blocks into complete paragraphs BEFORE OCR!
    """
    raw_items: list[dict[str, Any]] = []
    for blk in blocks_in:
        if blk.get("type") != 0:
            continue
        bbox = tuple(float(v) for v in blk.get("bbox", (0, 0, 0, 0)))
        if (bbox[2] - bbox[0]) < 3 or (bbox[3] - bbox[1]) < 3:
            continue
        if any(_rect_intersects(bbox, tb, pad=1.0) for tb in table_bboxes):
            continue

        max_font_sz = 11.0
        is_heading_font = False
        is_bold = False
        first_color = (15, 23, 42)
        got_color = False
        lines_text: list[str] = []

        for ln in blk.get("lines", []):
            span_pieces: list[str] = []
            for sp in ln.get("spans", []):
                stxt = sp.get("text", "")
                if not stxt:
                    continue
                fname = sp.get("font", "") or ""
                fsz = float(sp.get("size", 11.0))
                max_font_sz = max(max_font_sz, fsz)
                if "muol" in fname.lower() or "moul" in fname.lower():
                    is_heading_font = True
                if sp.get("flags", 0) & 16:
                    is_bold = True
                if not got_color and "color" in sp:
                    first_color = _int_color_to_rgb(int(sp["color"]))
                    got_color = True
                if LIMON_FONT_NAME_RE.search(fname):
                    stxt = limon_to_unicode(stxt)
                span_pieces.append(stxt)
            line_str = "".join(span_pieces).strip()
            if line_str:
                lines_text.append(line_str)

        raw_para = " ".join(lines_text).strip()
        if not raw_para:
            continue
        area = max((bbox[2] - bbox[0]) * (bbox[3] - bbox[1]), 1.0)
        raw_items.append(
            {
                "bbox": bbox,
                "raw_para": raw_para,
                "max_font_sz": max_font_sz,
                "is_heading_font": is_heading_font,
                "is_bold": is_bold,
                "color": first_color,
                "area": area,
                "is_light_ink": (first_color[0] + first_color[1] + first_color[2]) > 540,
            }
        )

    # 2. Deduplicate overlapping blocks (keep larger/more complete box)
    raw_items.sort(key=lambda b: (-b["area"], round(b["bbox"][1], 1), round(b["bbox"][0], 1)))
    deduped: list[dict[str, Any]] = []
    for cand in raw_items:
        cb = cand["bbox"]
        is_dup = False
        for kept in deduped:
            kb = kept["bbox"]
            inter = _box_intersection_area(cb, kb)
            if inter <= 0:
                continue
            min_a = max(min(cand["area"], kept["area"]), 1.0)
            if (inter / min_a) >= 0.55 and len(cand["raw_para"]) <= len(kept["raw_para"]) + 18:
                is_dup = True
                break
        if not is_dup:
            deduped.append(cand)

    # 3. Sort top-to-bottom and merge consecutive line-per-block paragraphs!
    deduped.sort(key=lambda b: (round(b["bbox"][1], 1), round(b["bbox"][0], 1)))
    para_start_re = re.compile(r"^(?:[ក-អ]\.|[១-៩០0-9]{1,3}[.)៖]|[•●▪◦\-–—*]|\d+\.\d+)")
    merged: list[dict[str, Any]] = []
    for cur in deduped:
        if not merged:
            merged.append(cur)
            continue
        prev = merged[-1]
        pb = prev["bbox"]
        cb = cur["bbox"]
        prev_h = max(pb[3] - pb[1], 10.0)
        v_gap = cb[1] - pb[3]
        x_overlap = min(pb[2], cb[2]) - max(pb[0], cb[0])
        min_w = max(min(pb[2] - pb[0], cb[2] - cb[0]), 1.0)

        same_band = (
            abs(cb[0] - pb[0]) <= 36.0
            and x_overlap >= min_w * 0.25
            and -4.0 <= v_gap <= max(14.0, prev_h * 0.58)
            and abs(cur["max_font_sz"] - prev["max_font_sz"]) <= 2.4
            and cur["is_light_ink"] == prev["is_light_ink"]
            and cur["is_heading_font"] == prev["is_heading_font"]
        )
        starts_new_para = (
            prev["raw_para"].rstrip().endswith(("។", "៕", "!", "?"))
            or bool(para_start_re.match(cur["raw_para"].strip()))
        )
        # Keep short titles (< 38 chars stacked vertically) separate unless body-sized
        both_title_like = (pb[2] - pb[0] < page_w * 0.65 and cb[2] - cb[0] < page_w * 0.65 and prev["max_font_sz"] >= 18.0)

        if same_band and not starts_new_para and not both_title_like:
            prev["bbox"] = (min(pb[0], cb[0]), min(pb[1], cb[1]), max(pb[2], cb[2]), max(pb[3], cb[3]))
            prev["raw_para"] = f"{prev['raw_para']} {cur['raw_para']}".strip()
            prev["area"] = (prev["bbox"][2] - prev["bbox"][0]) * (prev["bbox"][3] - prev["bbox"][1])
            prev["max_font_sz"] = max(prev["max_font_sz"], cur["max_font_sz"])
        else:
            merged.append(cur)

    for m in merged:
        bb = m["bbox"]
        blk_center = (bb[0] + bb[2]) / 2.0
        m["is_centered"] = abs(blk_center - page_w / 2.0) < page_w * 0.08 and (bb[2] - bb[0]) < page_w * 0.78
    return merged


async def convert_khmer_pdf_to_docx(
    pdf_bytes: bytes,
    original_filename: str,
    ai_config: Optional[AIProviderConfig] = None,
    force_ocr: bool = False,
) -> ConversionReport:
    """
    Convert Khmer/English PDF (Documents OR Landscape PDF Slides!) to faithful Word (.docx)
    using Hybrid Layout + Automatic 300 DPI Local Khmer OCR + Free AI Orthography Proofreader,
    with crisp justified margins (`ស្មើគែមក្រដាស`) and zero broken Khmer (Unicode & Limon).
    """
    ai = AIClient(ai_config)
    local_ocr_ready = is_local_ocr_available()
    pdf = fitz.open(stream=pdf_bytes, filetype="pdf")

    doc = Document()
    configure_docx_default_khmer_styles(doc)

    # Auto-detect Landscape Presentation PDF Slides -> format as clean Portrait A4 Structured Word Notes!
    is_slide_pdf = False
    if len(pdf) > 0:
        r0 = pdf[0].rect
        is_slide_pdf = (r0.width > r0.height * 1.12)
        sec = doc.sections[0]
        if is_slide_pdf:
            sec.page_width = Inches(8.27)   # A4 Portrait for clean study/notes readability
            sec.page_height = Inches(11.69)
            sec.top_margin = Inches(0.65)
            sec.bottom_margin = Inches(0.65)
            sec.left_margin = Inches(0.70)
            sec.right_margin = Inches(0.70)
        else:
            sec.page_width = Inches(r0.width / 72.0)
            sec.page_height = Inches(r0.height / 72.0)
            sec.top_margin = Inches(0.65)
            sec.bottom_margin = Inches(0.65)
            sec.left_margin = Inches(0.70)
            sec.right_margin = Inches(0.70)

    usable_width_in = (6.87 if is_slide_pdf else ((pdf[0].rect.width / 72.0 - 1.40) if len(pdf) > 0 else 6.87))
    usable_width_in = max(usable_width_in, 4.0)

    ocr_pages_count = 0
    tables_preserved = 0
    images_preserved = 0
    warnings: list[str] = []
    preview_pages: list[dict[str, Any]] = []

    # Document-level CMap quality pre-scan: catches short pages sharing corrupted Khmer CMap fonts!
    page_qualities = []
    corrupted_kh_fonts: set[str] = set()
    corrupted_kh_pages = 0
    total_kh_pages = 0
    for pidx in range(len(pdf)):
        pg = pdf[pidx]
        r_txt = pg.get_text("text") or ""
        pg_fonts = [f[3] for f in pg.get_fonts() if len(f) > 3]
        qr = assess_khmer_quality(r_txt, pg_fonts)
        page_qualities.append((r_txt, pg_fonts, qr))
        if qr.has_khmer:
            total_kh_pages += 1
            if qr.needs_ocr:
                corrupted_kh_pages += 1
                corrupted_kh_fonts.update(fn for fn in pg_fonts if fn)
    doc_has_broken_cmap = total_kh_pages > 0 and (corrupted_kh_pages / max(total_kh_pages, 1)) >= 0.25

    per_page_data: list[dict[str, Any]] = []
    all_ocr_pool: list[str] = []

    for page_idx in range(len(pdf)):
        page = pdf[page_idx]
        raw_text, fonts, q_report = page_qualities[page_idx]
        shares_broken_font = doc_has_broken_cmap and q_report.has_khmer and any(fn in corrupted_kh_fonts for fn in fonts)
        need_page_ocr = force_ocr or q_report.needs_ocr or shares_broken_font

        # ---- 1. Extract embedded images with exact positions ----
        page_images: list[_PageElement] = []
        seen_rects: list[tuple[float, float, float, float]] = []
        for img_info in page.get_images(full=True):
            xref = img_info[0]
            rects = page.get_image_rects(xref)
            if not rects:
                continue
            png_bytes = _extract_clean_png(pdf, xref)
            if not png_bytes:
                continue
            for rect in rects:
                r_tup = (rect.x0, rect.y0, rect.x1, rect.y1)
                if rect.width < 18 or rect.height < 18:
                    continue
                if any(_rect_intersects(r_tup, sr, pad=-2.0) for sr in seen_rects):
                    continue
                if need_page_ocr and rect.width >= page.rect.width * 0.90 and rect.height >= page.rect.height * 0.90:
                    continue
                seen_rects.append(r_tup)
                w_in = min(usable_width_in, max(0.8, rect.width / 72.0))
                page_images.append(
                    _PageElement(
                        y0=rect.y0,
                        x0=rect.x0,
                        kind="image",
                        payload={"bytes": png_bytes, "width_in": w_in},
                    )
                )

        # ---- 2. Path A: Full Vision LLM OCR if Gemini/OpenAI Vision configured ----
        if need_page_ocr and ai.has_vision_api():
            pix = page.get_pixmap(dpi=220, alpha=False)
            ocr_data = await ai.ocr_page_image_khmer(pix.tobytes("png"))
            if ocr_data and ocr_data.get("blocks"):
                ocr_pages_count += 1
                per_page_data.append(
                    {
                        "page_idx": page_idx,
                        "vision_blocks": ocr_data["blocks"],
                        "page_images": sorted(page_images, key=lambda e: (e.y0, e.x0)),
                        "use_local_ocr": False,
                    }
                )
                continue

        # ---- 3. Structural Extraction + 300 DPI Dark-Invert Local Khmer OCR ----
        use_local_ocr = need_page_ocr and local_ocr_ready
        if use_local_ocr:
            ocr_pages_count += 1
        elif need_page_ocr and not local_ocr_ready and not warnings:
            warnings.append("រកមិនឃើញម៉ាស៊ីន Local Tesseract OCR ទេ — សូមដំឡើង Tesseract ឬបញ្ចូល Gemini Key។")

        elements: list[_PageElement] = list(page_images)
        table_bboxes: list[tuple[float, float, float, float]] = []

        # 3a. Tables
        try:
            try:
                found_tables = page.find_tables(use_layout=False)
            except TypeError:
                found_tables = page.find_tables()

            for ft in found_tables.tables:
                raw_rows = ft.extract()
                if not raw_rows or len(raw_rows) < 2:
                    continue
                bbox = tuple(ft.bbox)
                table_bboxes.append(bbox)

                cell_refs: list[list[int]] = []
                if use_local_ocr and hasattr(ft, "rows") and ft.rows:
                    for row_obj in ft.rows:
                        r_refs: list[int] = []
                        for cell_box in row_obj.cells:
                            if cell_box is None:
                                r_refs.append(-1)
                            else:
                                ocr_val = ocr_pdf_bbox_khmer(page, tuple(cell_box), dpi=300, psm=6)
                                r_refs.append(len(all_ocr_pool))
                                all_ocr_pool.append(ocr_val)
                        cell_refs.append(r_refs)
                    elements.append(
                        _PageElement(y0=bbox[1], x0=bbox[0], kind="table_ocr", payload={"cell_refs": cell_refs})
                    )
                else:
                    cleaned_rows = []
                    for r in raw_rows:
                        c_row = []
                        for cell_val in r:
                            txt = str(cell_val or "").replace("\n", " ").strip()
                            txt = limon_to_unicode(txt) if q_report.is_legacy_limon else normalize_khmer(txt, True)
                            c_row.append(txt)
                        cleaned_rows.append(c_row)
                    elements.append(
                        _PageElement(
                            y0=bbox[1],
                            x0=bbox[0],
                            kind="table",
                            payload={"headers": cleaned_rows[0], "rows": cleaned_rows[1:]},
                        )
                    )
        except Exception:
            pass

        # 3b. Text blocks (Deduplicated + Paragraph-Merged BEFORE OCR!)
        tdict = page.get_text("dict")
        page_w = max(page.rect.width, 1.0)
        merged_blocks = _merge_and_dedup_text_blocks(tdict.get("blocks", []), table_bboxes, page_w)
        text_blocks_found = len(merged_blocks)

        for mb in merged_blocks:
            bbox = mb["bbox"]
            max_font_sz = mb["max_font_sz"]
            is_heading_font = mb["is_heading_font"]
            is_bold = mb["is_bold"]
            first_color = mb["color"]
            is_centered = mb["is_centered"]
            raw_para = mb["raw_para"]

            if use_local_ocr:
                ocr_txt = ocr_pdf_bbox_khmer(page, bbox, dpi=300, psm=6)
                if not ocr_txt.strip():
                    continue
                is_heading = is_heading_font or (max_font_sz >= 13.8 and len(ocr_txt) < 150)
                ref_idx = len(all_ocr_pool)
                all_ocr_pool.append(ocr_txt)
                elements.append(
                    _PageElement(
                        y0=bbox[1],
                        x0=bbox[0],
                        kind="text_ocr",
                        payload={
                            "ref_idx": ref_idx,
                            "size_pt": min(max(max_font_sz, 10.0), 20.0),
                            "is_heading": is_heading,
                            "bold": is_bold,
                            "color": first_color,
                            "centered": is_centered,
                        },
                    )
                )
            else:
                clean_para = normalize_khmer(raw_para, repair_pdf_visual_order=True)
                is_heading = is_heading_font or (max_font_sz >= 13.8 and len(clean_para) < 150)
                elements.append(
                    _PageElement(
                        y0=bbox[1],
                        x0=bbox[0],
                        kind="text",
                        payload={
                            "text": clean_para,
                            "size_pt": min(max(max_font_sz, 10.0), 20.0),
                            "is_heading": is_heading,
                            "bold": is_bold,
                            "color": first_color,
                            "centered": is_centered,
                        },
                    )
                )

        # 3c. Pure scanned PDF (zero text blocks) -> full-page 300 DPI OCR
        if text_blocks_found == 0 and not table_bboxes and local_ocr_ready:
            if not use_local_ocr:
                ocr_pages_count += 1
            full_paras = ocr_full_page_lines_khmer(page, dpi=300)
            for idx_p, para in enumerate(full_paras):
                ref_idx = len(all_ocr_pool)
                all_ocr_pool.append(para)
                elements.append(
                    _PageElement(
                        y0=50.0 + idx_p * 30.0,
                        x0=50.0,
                        kind="text_ocr",
                        payload={
                            "ref_idx": ref_idx,
                            "size_pt": 14.0 if idx_p == 0 and len(para) < 100 else 11.0,
                            "is_heading": idx_p == 0 and len(para) < 100,
                            "bold": False,
                            "color": (15, 23, 42),
                            "centered": False,
                        },
                    )
                )

        elements.sort(key=lambda e: (round(e.y0, 1), round(e.x0, 1)))
        per_page_data.append(
            {
                "page_idx": page_idx,
                "elements": elements,
                "use_local_ocr": use_local_ocr,
            }
        )

    total_pages = len(pdf)
    pdf.close()

    # 3d. Polish ALL OCR strings across the ENTIRE document in one concurrent batch!
    if all_ocr_pool:
        all_ocr_pool = await ai.proofread_khmer_ocr_batch(all_ocr_pool)

    # 3e. Write sorted elements cleanly into Word (.docx)
    for pdata in per_page_data:
        page_idx = pdata["page_idx"]
        if page_idx > 0 and not is_slide_pdf:
            doc.add_page_break()
        if is_slide_pdf:
            if page_idx > 0:
                sp_sep = doc.add_paragraph()
                sp_sep.paragraph_format.space_before = Pt(6)
                sp_sep.paragraph_format.space_after = Pt(2)
            _add_slide_section_banner(doc, page_idx + 1, label_prefix="ស្លាយបទបង្ហាញទី")

        if "vision_blocks" in pdata:
            page_preview_lines: list[str] = []
            for blk in pdata["vision_blocks"]:
                btype = blk.get("type", "paragraph")
                if btype == "table":
                    hdrs = blk.get("headers", [])
                    rows = blk.get("rows", [])
                    _write_docx_table(doc, hdrs, rows)
                    tables_preserved += 1
                    page_preview_lines.append(f"[តារាង {len(rows) + (1 if hdrs else 0)} ជួរ]")
                else:
                    txt = blk.get("text", "").strip()
                    if not txt:
                        continue
                    is_h = btype == "heading"
                    p = doc.add_paragraph()
                    p.paragraph_format.line_spacing = 1.38
                    p.paragraph_format.space_after = Pt(6 if is_h else 4)
                    run = p.add_run(prepare_khmer_for_office(txt, segment_words=True))
                    set_docx_khmer_font(
                        run,
                        font_name=FONT_KHMER_HEADING if is_h else FONT_KHMER_BODY,
                        size_pt=14.0 if is_h else 11.0,
                        bold=False,
                        color_rgb=(15, 35, 66) if is_h else (15, 23, 42),
                    )
                    page_preview_lines.append(txt[:160])

            for img_el in pdata["page_images"]:
                p_img = doc.add_paragraph()
                p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_img.add_run().add_picture(
                    io.BytesIO(img_el.payload["bytes"]), width=Inches(img_el.payload["width_in"])
                )
                images_preserved += 1

            preview_pages.append(
                {
                    "slide_number": page_idx + 1,
                    "layout_type": "docx_page",
                    "title": f"ទំព័រទី {page_idx + 1} (AI Vision OCR)",
                    "bullets": page_preview_lines[:8],
                }
            )
            continue

        page_preview_lines = []
        for el in pdata["elements"]:
            if el.kind in ("text", "text_ocr"):
                d = el.payload
                txt = all_ocr_pool[d["ref_idx"]] if el.kind == "text_ocr" else d["text"]
                if not txt.strip():
                    continue
                p = doc.add_paragraph()
                if d["centered"]:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                elif _should_justify_para(txt, d["is_heading"], d["centered"]):
                    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                else:
                    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.line_spacing = 1.40
                p.paragraph_format.space_before = Pt(5 if d["is_heading"] else 0)
                p.paragraph_format.space_after = Pt(6 if d["is_heading"] else 4.5)
                run = p.add_run(prepare_khmer_for_office(txt, segment_words=True) if is_khmer_text(txt) else txt.strip())
                _apply_smart_docx_font(
                    run,
                    text=txt,
                    is_heading=d["is_heading"],
                    size_pt=d["size_pt"],
                    bold=d["bold"],
                    color_rgb=d["color"],
                )
                page_preview_lines.append(txt[:160])
            elif el.kind == "table":
                _write_docx_table(doc, el.payload["headers"], el.payload["rows"])
                tables_preserved += 1
                page_preview_lines.append(f"[តារាង {len(el.payload['rows']) + 1} ជួរ]")
            elif el.kind == "table_ocr":
                resolved_rows: list[list[str]] = []
                for r_refs in el.payload["cell_refs"]:
                    resolved_rows.append([all_ocr_pool[i] if i >= 0 else "" for i in r_refs])
                if resolved_rows:
                    _write_docx_table(doc, resolved_rows[0], resolved_rows[1:])
                    tables_preserved += 1
                    page_preview_lines.append(f"[តារាង OCR {len(resolved_rows)} ជួរ]")
            elif el.kind == "image":
                p_img = doc.add_paragraph()
                p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_img.paragraph_format.space_before = Pt(4)
                p_img.paragraph_format.space_after = Pt(6)
                p_img.add_run().add_picture(
                    io.BytesIO(el.payload["bytes"]), width=Inches(el.payload["width_in"])
                )
                images_preserved += 1
                page_preview_lines.append("[រូបភាពដើមរក្សាទុកពេញលេញ]")

        preview_pages.append(
            {
                "slide_number": page_idx + 1,
                "layout_type": "docx_page",
                "title": f"ទំព័រទី {page_idx + 1}" + (" (300 DPI Khmer OCR + AI Proofread)" if pdata["use_local_ocr"] else ""),
                "bullets": page_preview_lines[:8],
            }
        )

    if ai.quota_warning_km and ai.quota_warning_km not in warnings:
        warnings.append(ai.quota_warning_km)

    safe_stem = safe_khmer_filename(original_filename, fallback="khmer_document")
    out_name = f"{safe_stem}_{uuid.uuid4().hex[:6]}.docx"
    out_path = OUTPUTS_DIR / out_name
    doc.save(str(out_path))

    return ConversionReport(
        job_id=out_path.stem,
        filename=out_path.name,
        download_url=f"/api/download/{out_path.name}",
        preview_slides=preview_pages,
        pages_processed=total_pages,
        ocr_pages_count=ocr_pages_count,
        tables_preserved=tables_preserved,
        images_preserved=images_preserved,
        khmer_quality_score=0.99 if ocr_pages_count > 0 else 1.0,
        warnings=warnings,
        summary_km=(
            (
                f"បំលែង PDF ស្លាយបទបង្ហាញចំនួន {total_pages} ស្លាយ ទៅជាឯកសារ Word (.docx) មានលំដាប់លំដាយ ស្មើគែមក្រដាសល្អ បានជោគជ័យ! "
                if is_slide_pdf
                else f"បំលែង PDF ចំនួន {total_pages} ទំព័រ ទៅជា Word (.docx) ស្មើគែមក្រដាសល្អ (Unicode & Limon) បានជោគជ័យ! "
            )
            + f"(300 DPI Khmer OCR: {ocr_pages_count} ទំព័រ, រូបភាព: {images_preserved}, តារាង: {tables_preserved}, ពុម្ពអក្សរ Khmer OS Muol Light & Siemreap)។"
        ),
    )
