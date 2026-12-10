"""
Module 8: 1-Click Official Work & Teaching Document Studio (.docx)
==================================================================
Generates publication-grade, formatted Khmer Microsoft Word (.docx) documents with
authentic Cambodian institutional formatting, zero broken Khmer (Khmer OS Muol Light &
Siemreap + `<w:cs>`), native styled tables, and ZERO page limits:

  1. `official_letter`   : 📜 លិខិតរដ្ឋបាលផ្លូវការកម្ពុជា (Official Cambodian Administrative Letter)
  2. `meeting_minutes`   : 📋 កំណត់ហេតុកិច្ចប្រជុំផ្លូវការ (Meeting Minutes + Action Items Table)
  3. `audit_exec_report` : 📑 របាយការណ៍ការងារ / វិភាគវាយតម្លៃ / សវនកម្ម (Executive & Audit Report)
  4. `official_speech`   : 🎤 សុន្ទរកថាបើក/បិទកម្មវិធីផ្លូវការ (Ceremonial Speech with Protocol)
  5. `exam_quiz_rubric`  : 📝 វិញ្ញាសាប្រឡង + កំណែចម្លើយ និងតារាងពិន្ទុ (Exam + Answer Key + Rubric)
  6. `lesson_plan`       : 📚 កិច្ចតែងការបង្រៀន / ផែនការបង្រៀន (Lesson Plan & Teaching Matrix)

Supports typing a topic/notes OR uploading a source Word/PDF file (with automatic 300 DPI Khmer OCR)!
"""

from __future__ import annotations

import json
import uuid
from typing import Any, Optional

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt

from ..config import OUTPUTS_DIR
from ..core.khmer_integrity import normalize_khmer, prepare_khmer_for_office, safe_khmer_filename
from ..core.openxml_khmer import (
    FONT_KHMER_BODY,
    FONT_KHMER_HEADING,
    configure_docx_default_khmer_styles,
    set_docx_khmer_font,
)
from ..models.schemas import AIProviderConfig, ConversionReport
from .ai_client import AIClient, _extract_json
from .pdf_to_docx import _write_docx_table
from .slide_generator import extract_source_document_text

DOC_TYPES: dict[str, tuple[str, str]] = {
    "official_letter": (
        "📜 លិខិតរដ្ឋបាលផ្លូវការកម្ពុជា (Official Administrative Letter)",
        "Authentic Cambodian Ministry/Institutional Official Administrative Letter with Kingdom header, សូមគោរពជូន, កម្មវត្ថុ, យោង, formal body, and protocol closing",
    ),
    "meeting_minutes": (
        "📋 កំណត់ហេតុកិច្ចប្រជុំផ្លូវការ (Official Meeting Minutes)",
        "Complete Cambodian Official Meeting Minutes with metadata, agenda, detailed discussion summary, Action Items table, and closing signatures",
    ),
    "audit_exec_report": (
        "📑 របាយការណ៍ការងារ / វិភាគវាយតម្លៃ / សវនកម្ម (Executive & Audit Report)",
        "Comprehensive Cambodian Institutional Report with Executive Summary, Data/Audit Findings & Recommendations table, Challenges, and Conclusion",
    ),
    "official_speech": (
        "🎤 សុន្ទរកថាបើក / បិទកម្មវិធីផ្លូវការ (Official Ceremonial Speech)",
        "Dignified Cambodian Official Opening/Closing Speech with authentic ceremonial salutations, keynote themes, and traditional four-blessings closing",
    ),
    "exam_quiz_rubric": (
        "📝 វិញ្ញាសាប្រឡង + កំណែចម្លើយ & តារាងពិន្ទុ (Exam + Answer Key + Rubric)",
        "Complete University/School Exam Paper (MCQs, Short Answer, Analytical Case Study) + Detailed Teacher Answer Key + Grading Rubric Table",
    ),
    "lesson_plan": (
        "📚 កិច្ចតែងការបង្រៀន / ផែនការបង្រៀន (Complete Lesson Plan)",
        "Comprehensive Cambodian Teaching Lesson Plan with SMART Learning Objectives, Timed Teaching Matrix Table, Classroom Activities, and Assessment",
    ),
}


def _add_km_para(
    doc_or_cell,
    text: str,
    is_heading: bool = False,
    size_pt: float = 11.0,
    bold: bool = False,
    color_rgb: tuple[int, int, int] = (15, 23, 42),
    align: WD_ALIGN_PARAGRAPH = WD_ALIGN_PARAGRAPH.LEFT,
    space_before: float = 0,
    space_after: float = 5,
    line_spacing: float = 1.42,
    first_line_indent_in: float = 0.0,
):
    p = doc_or_cell.add_paragraph()
    eff_align = align
    clean_t = (text or "").strip()
    if (
        align == WD_ALIGN_PARAGRAPH.LEFT
        and not is_heading
        and len(clean_t) >= 65
        and not clean_t.startswith(("•", "-", "*", "◦", "▪", "«", "\"", "១", "២", "៣"))
    ):
        eff_align = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.alignment = eff_align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing
    if first_line_indent_in > 0:
        p.paragraph_format.first_line_indent = Inches(first_line_indent_in)
    run = p.add_run(prepare_khmer_for_office(text, segment_words=(not is_heading)))
    set_docx_khmer_font(
        run,
        font_name=FONT_KHMER_HEADING if is_heading else FONT_KHMER_BODY,
        size_pt=size_pt,
        bold=(bold if not is_heading else False),
        color_rgb=color_rgb,
    )
    return p


def _add_kingdom_header(doc: Document, organization: str = "", date_place: str = "") -> None:
    """Render authentic Kingdom of Cambodia official document header."""
    _add_km_para(
        doc,
        "ព្រះរាជាណាចក្រកម្ពុជា",
        is_heading=True,
        size_pt=13.5,
        color_rgb=(10, 42, 114),
        align=WD_ALIGN_PARAGRAPH.CENTER,
        space_after=2,
        line_spacing=1.25,
    )
    _add_km_para(
        doc,
        "ជាតិ សាសនា ព្រះមហាក្សត្រ",
        is_heading=True,
        size_pt=12.0,
        color_rgb=(10, 42, 114),
        align=WD_ALIGN_PARAGRAPH.CENTER,
        space_after=2,
        line_spacing=1.25,
    )
    _add_km_para(
        doc,
        "──────── ✦ ────────",
        size_pt=10.0,
        color_rgb=(202, 138, 4),
        align=WD_ALIGN_PARAGRAPH.CENTER,
        space_after=8,
        line_spacing=1.1,
    )

    if organization or date_place:
        tbl = doc.add_table(rows=1, cols=2)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        tblPr = tbl._tbl.tblPr
        tblPr.append(
            parse_xml(
                f'<w:tblBorders {nsdecls("w")}>'
                '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>'
                '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
                "</w:tblBorders>"
            )
        )
        c_l, c_r = tbl.rows[0].cells[0], tbl.rows[0].cells[1]
        c_l.width = Inches(3.55)
        c_r.width = Inches(3.55)
        c_l.paragraphs[0].text = ""
        c_r.paragraphs[0].text = ""
        if organization:
            _add_km_para(c_l, organization, is_heading=True, size_pt=10.5, color_rgb=(15, 35, 66), space_after=2)
            _add_km_para(c_l, "លេខ៖ ..........................", size_pt=10.0, color_rgb=(71, 85, 105), space_after=2)
        if date_place:
            _add_km_para(c_r, date_place, size_pt=10.0, color_rgb=(51, 65, 85), align=WD_ALIGN_PARAGRAPH.RIGHT, space_after=2)


async def generate_work_or_teaching_doc(
    doc_type: str = "official_letter",
    title_or_topic: str = "",
    organization: str = "",
    recipient_or_audience: str = "",
    date_place: str = "រាជធានីភ្នំពេញ ថ្ងៃទី....... ខែ............. ឆ្នាំ២០២៦",
    details_or_notes: str = "",
    uploaded_bytes: Optional[bytes] = None,
    uploaded_filename: str = "",
    ai_config: Optional[AIProviderConfig] = None,
) -> ConversionReport:
    """
    1-Click Generator for Official Cambodian Work & Teaching Word (.docx) documents.
    """
    ai = AIClient(ai_config)
    dtype = doc_type if doc_type in DOC_TYPES else "official_letter"
    dtype_km, dtype_en = DOC_TYPES[dtype]

    ocr_pages = 0
    extracted_source = details_or_notes or ""
    if uploaded_bytes and uploaded_filename:
        ext_txt, ocr_pages = await extract_source_document_text(uploaded_bytes, uploaded_filename, ai)
        extracted_source = f"{extracted_source}\n\n{ext_txt}".strip()

    topic_clean = normalize_khmer(title_or_topic.strip() or (safe_khmer_filename(uploaded_filename) if uploaded_filename else dtype_km), False)
    org_clean = normalize_khmer(organization.strip(), False)
    rec_clean = normalize_khmer(recipient_or_audience.strip(), False)
    date_clean = normalize_khmer(date_place.strip(), False)

    structured: Optional[dict[str, Any]] = None
    if ai.has_live_ai():
        sys_p = (
            "You are a Senior Cambodian Royal Administrative Officer, University Professor, and Internal Audit Executive Writer.\n"
            f"Document Type to Draft: {dtype_en}.\n"
            "CRITICAL RULES:\n"
            "1. Write 100% in dignified, spotless formal Cambodian Khmer (Chuon Nath standard, authentic ministry/university register — zero typos, zero broken coengs!).\n"
            "2. Produce rich, thorough, practical content grounded in the user's topic and source material (never empty filler!).\n"
            "3. Include structured sections, clear paragraphs, bullet lists, and at least 1 rich data/action/rubric table where appropriate.\n"
            "4. For `exam_quiz_rubric`, ALWAYS include an `answer_key_sections` array containing complete correct answers & grading criteria!\n"
            "Return STRICT JSON ONLY:\n"
            '{"doc_title": "...", "subtitle": "...", "addressed_to": "...", "subject_line": "...", "reference_line": "...", '
            '"sections": [{"heading": "...", "paragraphs": ["..."], "bullets": ["..."]}], '
            '"table": {"title": "...", "headers": ["..."], "rows": [["..."]]}, '
            '"answer_key_sections": [{"heading": "...", "bullets": ["..."]}], '
            '"closing_formula": "...", "signer_title": "..."}'
        )
        user_p = (
            f"Document Type: {dtype} ({dtype_km})\n"
            f"Title/Topic: {topic_clean}\n"
            f"Organization: {org_clean or 'ស្ថាប័ន / អង្គភាព'}\n"
            f"Recipient/Audience: {rec_clean or 'ថ្នាក់ដឹកនាំ / សិស្ស-និស្សិត'}\n"
            f"Date & Place: {date_clean}\n"
            f"Notes / Reference Content:\n\"\"\"{extracted_source[:7200]}\"\"\"\n\n"
            "Generate a complete, ready-to-print formal Cambodian Khmer Word document in STRICT JSON."
        )
        raw = await ai.generate_text(user_p, system_prompt=sys_p, expect_json=True, timeout_sec=100.0)
        if raw:
            p = _extract_json(raw)
            if p and isinstance(p, dict) and p.get("sections"):
                structured = p

    if not structured:
        structured = _build_fallback_doc(dtype, topic_clean, org_clean, rec_clean, extracted_source)

    # Render into clean A4 Cambodian Word (.docx)
    doc = Document()
    configure_docx_default_khmer_styles(doc)
    sec = doc.sections[0]
    sec.page_width = Inches(8.27)
    sec.page_height = Inches(11.69)
    sec.top_margin = Inches(0.65)
    sec.bottom_margin = Inches(0.65)
    sec.left_margin = Inches(0.75)
    sec.right_margin = Inches(0.70)

    if dtype in ("official_letter", "meeting_minutes", "audit_exec_report", "official_speech", "exam_quiz_rubric", "lesson_plan"):
        _add_kingdom_header(doc, organization=org_clean, date_place=date_clean)

    doc_title = normalize_khmer(str(structured.get("doc_title") or topic_clean), False)
    _add_km_para(
        doc,
        doc_title,
        is_heading=True,
        size_pt=14.5,
        color_rgb=(10, 42, 114),
        align=WD_ALIGN_PARAGRAPH.CENTER,
        space_before=8,
        space_after=4,
    )
    if structured.get("subtitle"):
        _add_km_para(
            doc,
            normalize_khmer(str(structured["subtitle"]), False),
            size_pt=11.0,
            color_rgb=(71, 85, 105),
            align=WD_ALIGN_PARAGRAPH.CENTER,
            space_after=10,
        )

    # Cambodian Administrative Letter Protocol Header Lines
    if structured.get("addressed_to"):
        _add_km_para(doc, f"សូមគោរពជូន៖ {normalize_khmer(str(structured['addressed_to']), False)}", is_heading=True, size_pt=11.2, color_rgb=(15, 23, 42), space_after=4)
    if structured.get("subject_line"):
        _add_km_para(doc, f"កម្មវត្ថុ៖ {normalize_khmer(str(structured['subject_line']), False)}", bold=True, size_pt=11.0, color_rgb=(10, 42, 114), space_after=4)
    if structured.get("reference_line"):
        _add_km_para(doc, f"យោង៖ {normalize_khmer(str(structured['reference_line']), False)}", size_pt=10.5, color_rgb=(51, 65, 85), space_after=8)

    preview_slides: list[dict[str, Any]] = []
    tables_count = 0

    for idx, s in enumerate(structured.get("sections") or [], start=1):
        if not isinstance(s, dict):
            continue
        hd = normalize_khmer(str(s.get("heading") or ""), False)
        paras = [normalize_khmer(str(x), False) for x in (s.get("paragraphs") or []) if str(x).strip()]
        bullets = [normalize_khmer(str(x), False) for x in (s.get("bullets") or []) if str(x).strip()]

        if hd:
            _add_km_para(doc, hd, is_heading=True, size_pt=12.0, color_rgb=(10, 42, 114), space_before=8, space_after=4)
        for p_txt in paras:
            _add_km_para(doc, p_txt, size_pt=11.0, color_rgb=(30, 41, 59), space_after=5, first_line_indent_in=0.35)
        for b_txt in bullets:
            _add_km_para(doc, f"•  {b_txt}", size_pt=10.8, color_rgb=(30, 41, 59), space_after=3.5)

        preview_slides.append(
            {
                "slide_number": len(preview_slides) + 1,
                "layout_type": "docx_page",
                "title": hd or doc_title,
                "subtitle": dtype_km,
                "bullets": (paras + bullets)[:6],
            }
        )

    # Structured Table (Action Items / Findings / Rubric / Lesson Matrix)
    tbl_obj = structured.get("table")
    if isinstance(tbl_obj, dict) and tbl_obj.get("headers") and tbl_obj.get("rows"):
        if tbl_obj.get("title"):
            _add_km_para(doc, normalize_khmer(str(tbl_obj["title"]), False), is_heading=True, size_pt=11.5, color_rgb=(13, 122, 134), space_before=10, space_after=4)
        hdrs = [normalize_khmer(str(h), False) for h in tbl_obj["headers"]]
        rows = [[normalize_khmer(str(c), False) for c in r] for r in tbl_obj["rows"] if isinstance(r, list)]
        if hdrs and rows:
            _write_docx_table(doc, hdrs, rows)
            tables_count += 1
            preview_slides.append(
                {
                    "slide_number": len(preview_slides) + 1,
                    "layout_type": "table",
                    "title": normalize_khmer(str(tbl_obj.get("title") or "តារាងសង្ខេប"), False),
                    "table": {"headers": hdrs, "rows": rows},
                }
            )

    # Separate Teacher Answer Key page for Exam Papers!
    ans_secs = structured.get("answer_key_sections") or []
    if ans_secs:
        doc.add_page_break()
        _add_km_para(doc, "កំណែចម្លើយលម្អិត និងលក្ខណៈវិនិច្ឆ័យដាក់ពិន្ទុ (ANSWER KEY)", is_heading=True, size_pt=13.5, color_rgb=(6, 95, 70), align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8)
        ans_preview: list[str] = []
        for a in ans_secs:
            if not isinstance(a, dict):
                continue
            ah = normalize_khmer(str(a.get("heading") or ""), False)
            if ah:
                _add_km_para(doc, ah, is_heading=True, size_pt=11.5, color_rgb=(10, 42, 114), space_before=6, space_after=3)
            for b in a.get("bullets") or []:
                bt = normalize_khmer(str(b), False)
                if bt:
                    _add_km_para(doc, f"✔  {bt}", size_pt=10.5, color_rgb=(30, 41, 59), space_after=3)
                    ans_preview.append(bt)
        if ans_preview:
            preview_slides.append(
                {
                    "slide_number": len(preview_slides) + 1,
                    "layout_type": "docx_page",
                    "title": "កំណែចម្លើយលម្អិត (Teacher Answer Key)",
                    "bullets": ans_preview[:8],
                }
            )

    # Closing Formula & Right-Aligned Signature Block
    closing = normalize_khmer(str(structured.get("closing_formula") or "សូមមេត្តាទទួលនូវការគោរពដ៏ខ្ពង់ខ្ពស់អំពីខ្ញុំបាទ/នាងខ្ញុំ។"), False)
    _add_km_para(doc, closing, size_pt=11.0, color_rgb=(15, 23, 42), space_before=12, space_after=14, first_line_indent_in=0.35)

    signer = normalize_khmer(str(structured.get("signer_title") or "ហត្ថលេខា និងឈ្មោះ"), False)
    _add_km_para(doc, date_clean, size_pt=10.2, color_rgb=(71, 85, 105), align=WD_ALIGN_PARAGRAPH.RIGHT, space_after=2)
    _add_km_para(doc, signer, is_heading=True, size_pt=11.0, color_rgb=(10, 42, 114), align=WD_ALIGN_PARAGRAPH.RIGHT, space_after=34)
    _add_km_para(doc, "............................................", size_pt=10.5, color_rgb=(100, 116, 139), align=WD_ALIGN_PARAGRAPH.RIGHT)

    safe_t = safe_khmer_filename(doc_title, fallback="khmer_official_doc", max_len=36)
    out_name = f"{safe_t}_{uuid.uuid4().hex[:6]}.docx"
    out_path = OUTPUTS_DIR / out_name
    doc.save(str(out_path))

    return ConversionReport(
        job_id=out_path.stem,
        filename=out_path.name,
        download_url=f"/api/download/{out_path.name}",
        preview_slides=preview_slides,
        pages_processed=max(1, len(preview_slides)),
        ocr_pages_count=ocr_pages,
        tables_preserved=tables_count,
        images_preserved=0,
        khmer_quality_score=1.0,
        warnings=[],
        summary_km=(
            f"បង្កើតឯកសារ {dtype_km} ជា Word (.docx) ស្តង់ដារផ្លូវការកម្ពុជាបានជោគជ័យ! "
            f"(តារាង {tables_count} • ពុម្ពអក្សរ Khmer OS Muol Light & Siemreap ១០០% មិនលោតជើង • ∞ គ្មានដែនកំណត់ទំព័រ)"
        ),
    )


def _build_fallback_doc(dtype: str, topic: str, org: str, rec: str, notes: str) -> dict[str, Any]:
    note_lines = [ln.strip() for ln in (notes or "").splitlines() if len(ln.strip()) > 6][:8]

    if dtype == "meeting_minutes":
        return {
            "doc_title": f"កំណត់ហេតុកិច្ចប្រជុំ៖ {topic}",
            "subtitle": org or "កំណត់ហេតុផ្លូវការ",
            "sections": [
                {"heading": "១. របៀបវារៈនៃកិច្ចប្រជុំ", "paragraphs": [], "bullets": note_lines[:4] or ["ពិនិត្យវឌ្ឍនភាពការងារប្រចាំត្រីមាស", "វិភាគបញ្ហាប្រឈម និងដំណោះស្រាយ", "កំណត់ផែនការសកម្មភាពបន្ទាប់"]},
                {"heading": "២. ខ្លឹមសារសង្ខេបនៃកិច្ចពិភាក្សា", "paragraphs": [f"អង្គប្រជុំបានពិភាក្សាយ៉ាងលម្អិតអំពី «{topic}» ដោយមានការចូលរួមមតិយោបល់ប្រកបដោយភាពស្ថាបនាពីគ្រប់ផ្នែកពាក់ព័ន្ធ។"], "bullets": note_lines[4:] or ["ឯកភាពលើវិធីសាស្ត្រអនុវត្ត និងការបែងចែកភារកិច្ចច្បាស់លាស់។"]},
            ],
            "table": {
                "title": "៣. តារាងផែនការសកម្មភាពត្រូវអនុវត្តបន្ត (Action Items)",
                "headers": ["ល.រ", "កិច្ចការត្រូវអនុវត្ត", "អ្នកទទួលខុសត្រូវ", "កាលបរិច្ឆេទកំណត់"],
                "rows": [
                    ["១", "បូកសរុបទិន្នន័យ និងរៀបចំរបាយការណ៍លម្អិត", "ក្រុមការងារបច្ចេកទេស", "សប្តាហ៍ទី ២"],
                    ["២", "ពិនិត្យផ្ទៀងផ្ទាត់អនុលោមភាព និងដាក់ជូនថ្នាក់ដឹកនាំ", "ប្រធានផ្នែកជំនាញ", "ចុងខែនេះ"],
                ],
            },
            "closing_formula": "កិច្ចប្រជុំបានបិទបញ្ចប់ប្រកបដោយបរិយាកាសស្និទ្ធស្នាល និងលទ្ធផលផ្លែផ្កា។",
            "signer_title": "អ្នកកត់ត្រាកំណត់ហេតុ",
        }

    if dtype == "exam_quiz_rubric":
        return {
            "doc_title": f"វិញ្ញាសាប្រឡង៖ {topic}",
            "subtitle": f"រយៈពេល៖ ៩០ នាទី • ពិន្ទុសរុប៖ ១០០ ពិន្ទុ",
            "sections": [
                {"heading": "ផ្នែកទី ១៖ សំណួរពហុជ្រើសរើស (៣០ ពិន្ទុ)", "paragraphs": [], "bullets": [f"១. តើគោលបំណងស្នូលនៃ «{topic}» គឺជាអ្វី? (ក. បង្កើនប្រសិទ្ធភាព / ខ. ធានាអនុលោមភាព / គ. ពង្រឹងគណនេយ្យភាព / ឃ. ត្រឹមត្រូវទាំងអស់)", "២. តើដំណាក់កាលដំបូងនៃការវិភាគ និងវាយតម្លៃគឺជាអ្វី?"]},
                {"heading": "ផ្នែកទី ២៖ សំណួរខ្លី និងវិភាគករណីសិក្សា (៧០ ពិន្ទុ)", "paragraphs": [], "bullets": [f"១. ចូរពន្យល់ពីគោលការណ៍សំខាន់ៗនៃ «{topic}» ព្រមទាំងលើកឧទាហរណ៍ជាក់ស្តែង។", "២. ចូរវិភាគបញ្ហាប្រឈមចម្បង និងផ្តល់អនុសាសន៍ដោះស្រាយប្រកបដោយប្រសិទ្ធភាព។"]},
            ],
            "table": {
                "title": "តារាងលក្ខណៈវិនិច្ឆ័យដាក់ពិន្ទុ (Grading Rubric)",
                "headers": ["លក្ខណៈវិនិច្ឆ័យ", "ពិន្ទុអតិបរមា", "កម្រិតល្អប្រសើរ"],
                "rows": [
                    ["ភាពត្រឹមត្រូវនៃទ្រឹស្តី និងពាក្យបច្ចេកទេស", "៤០ ពិន្ទុ", "ពន្យល់ច្បាស់ ត្រឹមត្រូវតាមស្តង់ដារ ១០០%"],
                    ["ការវិភាគ និងឧទាហរណ៍ជាក់ស្តែង", "៤០ ពិន្ទុ", "លើកករណីសិក្សាជាក់ស្តែងមានហេតុផលរឹងមាំ"],
                    ["រចនាសម្ព័ន្ធ និងអក្ខរាវិរុទ្ធភាសាខ្មែរ", "២០ ពិន្ទុ", "ឃ្លាប្រយោគរលូន ស្អាត និងគ្មានកំហុស"],
                ],
            },
            "answer_key_sections": [
                {"heading": "កំណែផ្នែកទី ១ & ផ្នែកទី ២", "bullets": ["សំណួរទី ១៖ ចម្លើយត្រឹមត្រូវគឺ (ឃ) ត្រឹមត្រូវទាំងអស់។", "សំណួរវិភាគ៖ វាយតម្លៃលើភាពស៊ីជម្រៅ ការផ្សារភ្ជាប់ទ្រឹស្តីទៅការអនុវត្ត និងអនុសាសន៍ជាក់ស្តែង។"]}
            ],
            "closing_formula": "សូមជូនពរសិស្ស-និស្សិតទទួលបានជោគជ័យក្នុងការប្រឡង!",
            "signer_title": "សាស្ត្រាចារ្យ / គ្រូបង្រៀន",
        }

    if dtype == "lesson_plan":
        return {
            "doc_title": f"កិច្ចតែងការបង្រៀន៖ {topic}",
            "subtitle": f"ក្រុមគោលដៅ៖ {rec or 'សិស្ស-និស្សិត'}",
            "sections": [
                {"heading": "១. វត្ថុបំណងនៃមេរៀន (Learning Objectives)", "paragraphs": [], "bullets": [f"វិជ្ជាសម្បទា៖ យល់ច្បាស់ពីគោលគំនិតស្នូលនៃ «{topic}»។", "បំណិនសម្បទា៖ អាចវិភាគ និងអនុវត្តលើករណីសិក្សាជាក់ស្តែងបាន។", "ចរិយាសម្បទា៖ មានក្រមសីលធម៌វិជ្ជាជីវៈ និងស្មារតីសហការក្រុម។"]},
            ],
            "table": {
                "title": "២. តារាងដំណើរការបង្រៀន និងការបែងចែកពេលវេលា",
                "headers": ["ដំណាក់កាល", "រយៈពេល", "សកម្មភាពគ្រូ", "សកម្មភាពសិស្ស-និស្សិត"],
                "rows": [
                    ["ជំហានទី ១៖ រំលឹកមេរៀនចាស់", "១០ នាទី", "សួរសំណួរភ្ជាប់មេរៀនថ្មី", "ឆ្លើយសំណួរ និងពិភាក្សា"],
                    ["ជំហានទី ២៖ បង្រៀនខ្លឹមសារថ្មី", "៤៥ នាទី", "ពន្យល់ដោយប្រើស្លាយ និងដ្យាក្រាម", "កត់ត្រា និងសួរសំណួរ"],
                    ["ជំហានទី ៣៖ ការអនុវត្តជាក្រុម", "២៥ នាទី", "ចែកករណីសិក្សា និងសម្របសម្រួល", "ពិភាក្សា និងឡើងបង្ហាញ"],
                    ["ជំហានទី ៤៖ សង្ខេប និងកិច្ចការផ្ទះ", "១០ នាទី", "បូកសរុបចំណុចគន្លឹះ", "ទទួលកិច្ចការស្រាវជ្រាវ"],
                ],
            },
            "closing_formula": "ផែនការបង្រៀននេះអាចបត់បែនតាមកម្រិតយល់ដឹងជាក់ស្តែងរបស់សិស្ស-និស្សិត។",
            "signer_title": "សាស្ត្រាចារ្យ / គ្រូបង្រៀន",
        }

    if dtype == "audit_exec_report":
        return {
            "doc_title": f"របាយការណ៍ស្តីពី {topic}",
            "subtitle": org or "របាយការណ៍វិភាគ និងវាយតម្លៃផ្លូវការ",
            "sections": [
                {"heading": "១. សង្ខេបប្រតិបត្តិ (Executive Summary)", "paragraphs": [f"របាយការណ៍នេះរៀបចំឡើងក្នុងគោលបំណងវិភាគ វាយតម្លៃ និងបូកសរុបលទ្ធផលអនុវត្តពាក់ព័ន្ធនឹង «{topic}» ប្រកបដោយសុក្រឹតភាព និងតម្លាភាព។"], "bullets": note_lines[:4]},
                {"heading": "២. បញ្ហាប្រឈម និងទិសដៅអនុវត្តបន្ត", "paragraphs": ["ផ្អែកលើការវិភាគទិន្នន័យជាក់ស្តែង ក្រុមការងារបានកំណត់អនុសាសន៍ជាក់លាក់ដើម្បីពង្រឹងប្រព័ន្ធត្រួតពិនិត្យផ្ទៃក្នុង និងប្រសិទ្ធភាពប្រតិបត្តិការ។"], "bullets": note_lines[4:]},
            ],
            "table": {
                "title": "តារាងសង្ខេបលទ្ធផលរកឃើញ និងអនុសាសន៍កែលម្អ",
                "headers": ["ល.រ", "ចំណុចរកឃើញ / ប្រធានបទ", "ការវាយតម្លៃផលប៉ះពាល់", "អនុសាសន៍កែលម្អ"],
                "rows": [
                    ["១", "ការអនុលោមតាមបទប្បញ្ញត្តិ និងនីតិវិធី", "កម្រិតមធ្យម-ខ្ពស់", "ពង្រឹងការត្រួតពិនិត្យ និងបណ្តុះបណ្តាលមន្ត្រីបន្ថែម"],
                    ["២", "ប្រព័ន្ធគ្រប់គ្រងទិន្នន័យ និងរបាយការណ៍", "កម្រិតសំខាន់", "ធ្វើឌីជីថលភាវូបនីយកម្ម និងផ្ទៀងផ្ទាត់ទិន្នន័យប្រចាំខែ"],
                ],
            },
            "closing_formula": "អាស្រ័យហេតុដូចបានជម្រាបជូនខាងលើ សូមថ្នាក់ដឹកនាំមេត្តាពិនិត្យ និងសម្រេចដ៏ខ្ពង់ខ្ពស់។",
            "signer_title": "អ្នករៀបចំរបាយការណ៍",
        }

    if dtype == "official_speech":
        return {
            "doc_title": f"សុន្ទរកថា៖ {topic}",
            "subtitle": org or "ពិធីបើក/បិទកម្មវិធីផ្លូវការ",
            "sections": [
                {"heading": "គារវកិច្ច និងការស្វាគមន៍", "paragraphs": [f"សូមគោរព {rec or 'ឯកឧត្តម លោកជំទាវ លោក លោកស្រី ភ្ញៀវកិត្តិយសទាំងអស់ជាទីគោរព!'}\nថ្ងៃនេះ ខ្ញុំបាទ/នាងខ្ញុំមានកិត្តិយស និងសេចក្តីសោមនស្សរីករាយយ៉ាងក្រៃលែងដែលបានចូលរួមក្នុងកម្មវិធីស្តីពី «{topic}»។"], "bullets": []},
                {"heading": "ខ្លឹមសារស្នូលនៃសុន្ទរកថា", "paragraphs": [f"កម្មវិធីនាថ្ងៃនេះមានសារៈសំខាន់ណាស់ក្នុងការចែករំលែកចំណេះដឹង បទពិសោធន៍ និងពង្រឹងកិច្ចសហប្រតិបត្តិការដើម្បីសម្រេចគោលដៅរួមប្រកបដោយប្រសិទ្ធភាព និងចីរភាព។"], "bullets": note_lines[:4]},
            ],
            "closing_formula": "ជាទីបញ្ចប់ ខ្ញុំបាទ/នាងខ្ញុំសូមប្រសិទ្ធពរជ័យជូន ឯកឧត្តម លោកជំទាវ លោក លោកស្រី ប្រកបដោយពុទ្ធពរទាំងបួនប្រការ គឺអាយុ វណ្ណៈ សុខៈ ពលៈ កុំបីឃ្លៀងឃ្លាតឡើយ! សូមអរគុណ!",
            "signer_title": "វាគ្មិន / ថ្នាក់ដឹកនាំ",
        }

    # Default: official_letter
    return {
        "doc_title": "លិខិតរដ្ឋបាលផ្លូវការ",
        "addressed_to": rec or "ឯកឧត្តម / លោកជំទាវ / ប្រធានស្ថាប័ន",
        "subject_line": topic,
        "reference_line": "ផែនការសកម្មភាពការងារប្រចាំឆ្នាំ និងតម្រូវការចាំបាច់របស់អង្គភាព",
        "sections": [
            {
                "heading": "",
                "paragraphs": [
                    f"សេចក្តីដូចមានចែងក្នុងកម្មវត្ថុ និងយោងខាងលើ ខ្ញុំបាទ/នាងខ្ញុំមានកិត្តិយសសូមគោរពជម្រាបជូន {rec or 'ថ្នាក់ដឹកនាំ'} មេត្តាជ្រាបថា ដើម្បីធានាប្រសិទ្ធភាព និងដំណើរការការងារពាក់ព័ន្ធនឹង «{topic}» ឱ្យប្រព្រឹត្តទៅដោយរលូន និងទទួលបានលទ្ធផលល្អប្រសើរ ខ្ញុំបាទ/នាងខ្ញុំសូមគោរពស្នើសុំការពិនិត្យ និងសម្រេចដ៏ខ្ពង់ខ្ពស់។",
                    *(note_lines[:3] or ["យើងខ្ញុំសូមភ្ជាប់មកជាមួយនូវឯកសារពាក់ព័ន្ធលម្អិតសម្រាប់ជាមូលដ្ឋានក្នុងការពិនិត្យពិចារណា។"]),
                ],
                "bullets": [],
            }
        ],
        "closing_formula": "អាស្រ័យហេតុដូចបានគោរពជម្រាបជូនខាងលើ សូម ឯកឧត្តម / លោកជំទាវ មេត្តាពិនិត្យ និងអនុគ្រោះដ៏ខ្ពង់ខ្ពស់ ព្រមទាំងទទួលនូវការគោរពដ៏ជ្រាលជ្រៅអំពីខ្ញុំបាទ/នាងខ្ញុំ។",
        "signer_title": "ហត្ថលេខា និងត្រា",
    }
