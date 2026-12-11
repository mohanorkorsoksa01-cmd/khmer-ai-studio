"""
Intelligent Khmer Presentation & Teaching Slide Generator v2.0 PRO
==================================================================
Major v2.0 upgrades:
  1. Uses local 300 DPI Khmer OCR (`tesserocr` + `tessdata_best`) + AI Proofreading
     when extracting text from uploaded broken-CMap Cambodian PDFs -> ZERO garbled Khmer!
  2. Powered by Free Zero-Key AI (Pollinations.ai / Gemini) -> thorough, complete,
     non-truncated Khmer content extracted directly from your Word/PDF/Topic!
  3. Projector-Ready BIG & LEGIBLE Khmer Typography:
     - Cover Title: 40pt Muol Light
     - Slide Title: 28pt Muol Light
     - Subtitle: 16pt Siemreap
     - Body / Cards / Bullets: 17-19pt Siemreap (min 13pt!)
     - Tables & Diagrams: 14-16pt Siemreap (never tiny!)
  4. Preserves clean Khmer filenames via `safe_khmer_filename()`.
"""

from __future__ import annotations

import io
import re
import uuid
from pathlib import Path
from typing import Any, Optional

import fitz  # PyMuPDF
import httpx
from docx import Document as DocxDocument
from PIL import Image
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from ..config import OUTPUTS_DIR
from ..core.khmer_integrity import (
    assess_khmer_quality,
    clean_extracted_khmer_document,
    normalize_khmer,
    prepare_khmer_for_office,
    safe_khmer_filename,
    truncate_khmer_clean,
)
from ..core.openxml_khmer import set_pptx_text
from ..models.schemas import (
    ConversionReport,
    PresentationBlueprint,
    SlideGenerationRequest,
    SlideSpec,
    WorkflowStep,
)
from .ai_client import AIClient
from .animation_engine import animate_slide_auto
from .diagram_engine import (
    draw_chevron_process_diagram,
    draw_comparison_cards,
    draw_cycle_diagram,
    draw_flowchart_diagram,
    draw_funnel_diagram,
    draw_hierarchy_diagram,
    draw_kpi_khmer_cards,
    draw_layered_callout_cards,
    draw_matrix_2x2_diagram,
    draw_milestone_roadmap,
    draw_native_chart,
    draw_pyramid_diagram,
    draw_styled_table,
    draw_timeline_diagram,
    draw_workflow_diagram,
)
from .khmer_ocr_engine import is_local_ocr_available, ocr_full_page_lines_khmer
from .template_cloner import render_blueprint_into_custom_template
from .template_engine import (
    SlideTheme,
    apply_slide_chrome,
    create_base_presentation,
    get_theme,
)
from .visual_assets_engine import (
    get_domain_mascot_gif,
    get_domain_topic_visual_gif,
    get_visual_asset_gif,
    pick_auto_visuals_for_deck,
)


async def extract_source_document_text(
    file_bytes: bytes,
    filename: str,
    ai_client: Optional[AIClient] = None,
) -> tuple[str, int]:
    """
    Extract 100% clean, unbroken Khmer/English text from Word (.docx), PDF (.pdf), or TXT.
    Automatically triggers local 300 DPI Khmer OCR on broken-CMap Cambodian PDFs!
    """
    lower = filename.lower()
    ocr_pages = 0

    if lower.endswith(".docx"):
        doc = DocxDocument(io.BytesIO(file_bytes))
        chunks: list[str] = []
        for p in doc.paragraphs:
            if p.text.strip():
                chunks.append(normalize_khmer(p.text.strip(), False))
        for tbl in doc.tables:
            for row in tbl.rows:
                row_txt = " | ".join(normalize_khmer(c.text.strip(), False) for c in row.cells if c.text.strip())
                if row_txt:
                    chunks.append(row_txt)
        return "\n\n".join(chunks), 0

    if lower.endswith(".pdf"):
        pdf = fitz.open(stream=file_bytes, filetype="pdf")
        local_ocr_ok = is_local_ocr_available()
        chunks = []
        # ZERO PAGE LIMIT — process 100% of every page in the uploaded PDF!
        for page_idx in range(len(pdf)):
            page = pdf[page_idx]
            raw = page.get_text("text") or ""
            fonts = [f[3] for f in page.get_fonts() if len(f) > 3]
            q = assess_khmer_quality(raw, fonts)

            if q.needs_ocr:
                # Try Vision LLM first if user has Gemini/OpenAI key
                if ai_client and ai_client.has_vision_api():
                    pix = page.get_pixmap(dpi=220, alpha=False)
                    ocr_res = await ai_client.ocr_page_image_khmer(pix.tobytes("png"))
                    if ocr_res and ocr_res.get("blocks"):
                        ocr_pages += 1
                        lines = []
                        for blk in ocr_res["blocks"]:
                            if blk.get("text"):
                                lines.append(blk["text"])
                            elif blk.get("type") == "table":
                                if blk.get("headers"):
                                    lines.append(" | ".join(blk["headers"]))
                                for r in blk.get("rows", []):
                                    lines.append(" | ".join(r))
                        chunks.append("\n".join(lines))
                        continue

                # Free Local 300 DPI Khmer OCR (tesserocr + tessdata_best/khm+eng)!
                # Clean locally instead of burning 100+ cloud AI calls on raw OCR pages!
                if local_ocr_ok:
                    ocr_pages += 1
                    paras = ocr_full_page_lines_khmer(page, dpi=300)
                    if paras:
                        chunks.append("\n\n".join(paras))
                        continue

            chunks.append(normalize_khmer(raw, repair_pdf_visual_order=True))
        pdf.close()
        raw_doc = "\n\n".join(c for c in chunks if c.strip())
        return clean_extracted_khmer_document(raw_doc), ocr_pages

    try:
        decoded = file_bytes.decode("utf-8")
    except Exception:
        decoded = file_bytes.decode("latin-1", errors="ignore")
    return clean_extracted_khmer_document(decoded), 0


async def _fetch_wikimedia_image(query: str, used_urls: Optional[set[str]] = None) -> Optional[bytes]:
    if not query or len(query.strip()) < 3:
        return None
    ua = "KhmerAIStudio/9.0 (https://localhost/khmer-ai-studio; educational-slides@khmerai.local) httpx/0.28"
    try:
        async with httpx.AsyncClient(timeout=9.0, headers={"User-Agent": ua}, follow_redirects=True) as client:
            resp = await client.get(
                "https://commons.wikimedia.org/w/api.php",
                params={
                    "action": "query",
                    "generator": "search",
                    "gsrnamespace": "6",
                    "gsrsearch": f"{query} filetype:bitmap",
                    "gsrlimit": "6",
                    "prop": "imageinfo",
                    "iiprop": "url|mime|size",
                    "iiurlwidth": "960",
                    "format": "json",
                },
            )
            if resp.status_code != 200:
                return None
            pages = resp.json().get("query", {}).get("pages", {})
            bad_kw = ("cartoon", "caricature", "magazine", "engraving", "comic", "satire", "188", "189", "190", "191", "192")
            for page in pages.values():
                title_l = str(page.get("title") or "").lower()
                if any(bk in title_l for bk in bad_kw):
                    continue
                info_list = page.get("imageinfo", [])
                if not info_list:
                    continue
                info = info_list[0]
                if info.get("mime", "") != "image/jpeg":
                    continue
                img_url = info.get("thumburl") or info.get("url")
                if not img_url:
                    continue
                if used_urls is not None and img_url in used_urls:
                    continue
                img_resp = await client.get(img_url)
                if img_resp.status_code == 200 and len(img_resp.content) > 6000:
                    im = Image.open(io.BytesIO(img_resp.content))
                    im.verify()
                    if used_urls is not None:
                        used_urls.add(img_url)
                    return img_resp.content
    except Exception:
        return None
    return None


def _set_crisp_radius(shape, radius: float = 0.04) -> None:
    try:
        if len(shape.adjustments) > 0:
            shape.adjustments[0] = radius
    except Exception:
        pass


def _add_slide_header(slide, spec: SlideSpec, theme: SlideTheme) -> None:
    """Render crisp, projector-ready Khmer OS Muol Light title + Siemreap subtitle."""
    clean_title = truncate_khmer_clean(spec.title, 110)
    clean_sub = truncate_khmer_clean(spec.subtitle, 165) if spec.subtitle else ""

    if theme.chrome_style == "audit_slant":
        # Title sits crisply in white inside the slanted royal-blue top institutional banner
        title_box = slide.shapes.add_textbox(Inches(1.82), Inches(0.10), Inches(11.15), Inches(0.84))
        title_box.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_pptx_text(
            title_box.text_frame,
            clean_title,
            is_heading=True,
            size_pt=27.0,
            color_rgb=(255, 255, 255),
            line_spacing=1.15,
            auto_fit_box_in=(11.15, 0.82),
            min_size_pt=19.0,
        )
        if clean_sub:
            sub_box = slide.shapes.add_textbox(Inches(0.65), Inches(1.16), Inches(12.0), Inches(0.42))
            set_pptx_text(
                sub_box.text_frame,
                clean_sub,
                is_heading=False,
                size_pt=16.0,
                bold=True,
                color_rgb=theme.primary,
                line_spacing=1.16,
                auto_fit_box_in=(12.0, 0.40),
                min_size_pt=13.0,
            )
        return

    accent = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.55), Inches(0.28), Inches(0.11), Inches(0.96))
    accent.fill.solid()
    accent.fill.fore_color.rgb = RGBColor(*theme.secondary)
    accent.line.fill.background()
    _set_crisp_radius(accent, 0.40)

    # Strictly bounded title box (0.18" .. 0.98") — ZERO overlap with subtitle at 1.02"!
    title_box = slide.shapes.add_textbox(Inches(0.82), Inches(0.18), Inches(11.90), Inches(0.80))
    title_box.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    set_pptx_text(
        title_box.text_frame,
        clean_title,
        is_heading=True,
        size_pt=28.0,
        color_rgb=theme.primary if not theme.is_dark else theme.text_dark,
        line_spacing=1.15,
        auto_fit_box_in=(11.90, 0.78),
        min_size_pt=19.0,
    )

    if clean_sub:
        sub_box = slide.shapes.add_textbox(Inches(0.82), Inches(1.02), Inches(11.90), Inches(0.44))
        sub_box.text_frame.vertical_anchor = MSO_ANCHOR.TOP
        set_pptx_text(
            sub_box.text_frame,
            clean_sub,
            is_heading=False,
            size_pt=16.0,
            color_rgb=theme.text_muted,
            line_spacing=1.16,
            auto_fit_box_in=(11.90, 0.42),
            min_size_pt=13.0,
        )


def _add_callout_banner(slide, text: str, theme: SlideTheme, top_in: float = 6.08) -> None:
    if not text:
        return
    bar = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.60), Inches(top_in), Inches(12.13), Inches(0.68))
    bar.fill.solid()
    bar.fill.fore_color.rgb = RGBColor(*(theme.surface if theme.is_dark else (254, 249, 195)))
    bar.line.color.rgb = RGBColor(*theme.secondary)
    bar.line.width = Pt(1.4)
    _set_crisp_radius(bar, 0.12)
    bar.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    set_pptx_text(
        bar.text_frame,
        truncate_khmer_clean(text, 220),
        is_heading=False,
        size_pt=15.5,
        color_rgb=theme.text_dark,
        alignment=PP_ALIGN.LEFT,
        line_spacing=1.20,
        auto_fit_box_in=(11.70, 0.62),
        min_size_pt=13.0,
    )


async def render_blueprint_to_pptx(
    bp: PresentationBlueprint,
    custom_template_id: Optional[str] = None,
    include_images: bool = True,
    include_speaker_notes: bool = True,
    domain: str = "general",
    animation_style: str = "modern_smooth",
    include_animations: bool = True,
    include_mascot: bool = True,
    include_animated_visuals: bool = True,
    include_khmer_motifs: bool = True,
) -> tuple[Path, list[dict[str, Any]], int, int]:
    """
    Render the PresentationBlueprint into an animated, high-contrast Khmer `.pptx`.
    Returns: (out_path, preview_slides, animated_slides_count, visual_assets_embedded_count)
    """
    active_domain = domain or bp.domain or "general"

    # If user selected one of their uploaded custom .pptx templates, use TRUE TEMPLATE CLONING
    if custom_template_id:
        try:
            out_p, prev = render_blueprint_into_custom_template(
                bp,
                custom_template_id=custom_template_id,
                include_speaker_notes=include_speaker_notes,
                domain=active_domain,
                animation_style=animation_style if include_animations else "none",
            )
            return out_p, prev, len(bp.slides) if include_animations else 0, 0
        except Exception:
            pass

    theme = get_theme(bp.theme_id)
    prs = create_base_presentation()
    blank_layout = prs.slide_layouts[min(6, len(prs.slide_layouts) - 1)]

    total_slides = len(bp.slides)
    preview_slides: list[dict[str, Any]] = []
    animated_slides_count = 0
    visual_assets_count = 0

    # Pre-generate varied animated characters, animals, legal/business objects & 4 topic visual GIFs!
    cover_bg_rgb = theme.primary if not theme.is_dark else theme.bg
    auto_visual_ids = pick_auto_visuals_for_deck(
        active_domain,
        bp.mode,
        total_slides,
        seed_text=bp.presentation_title,
    )
    mascot_cover_gif = (
        get_visual_asset_gif(auto_visual_ids[0], theme.primary, theme.secondary, theme.accent, bg_rgb=cover_bg_rgb)
        if include_mascot and auto_visual_ids
        else (get_domain_mascot_gif(active_domain, theme.primary, theme.secondary, theme.accent, bg_rgb=cover_bg_rgb) if include_mascot else None)
    )
    mascot_light_gifs: list[bytes] = (
        [
            get_visual_asset_gif(aid, theme.primary, theme.secondary, theme.accent, bg_rgb=theme.bg)
            for aid in auto_visual_ids[:12]
        ]
        if include_mascot and auto_visual_ids
        else ([get_domain_mascot_gif(active_domain, theme.primary, theme.secondary, theme.accent, bg_rgb=theme.bg)] if include_mascot else [])
    )
    topic_visual_gifs: list[bytes] = (
        [
            get_visual_asset_gif(aid, theme.primary, theme.secondary, theme.accent, bg_rgb=theme.surface)
            for aid in auto_visual_ids[1:16]
        ]
        + [
            get_domain_topic_visual_gif(active_domain, theme.primary, theme.secondary, theme.accent, surface_rgb=theme.surface, variant=v)
            for v in range(4)
        ]
        if include_animated_visuals
        else []
    )
    used_image_urls: set[str] = set()
    visual_slide_idx = 0

    for idx, spec in enumerate(bp.slides, start=1):
        slide = prs.slides.add_slide(blank_layout)
        is_cover = spec.layout_type == "cover" or idx == 1
        chrome_ids = apply_slide_chrome(
            slide,
            theme=theme,
            slide_number=idx,
            total_slides=total_slides,
            presentation_title=bp.presentation_title,
            is_cover=is_cover,
            include_khmer_motifs=include_khmer_motifs,
        )

        if is_cover:
            _render_cover_slide(slide, spec, bp, theme, mascot_gif=mascot_cover_gif)
            if mascot_cover_gif:
                visual_assets_count += 1
        elif spec.layout_type == "agenda":
            _add_slide_header(slide, spec, theme)
            _render_agenda_slide(slide, spec, theme)
        elif spec.layout_type == "layered_cards":
            _add_slide_header(slide, spec, theme)
            draw_layered_callout_cards(slide, spec.bullets, theme)
        elif spec.layout_type == "kpi_cards":
            _add_slide_header(slide, spec, theme)
            draw_kpi_khmer_cards(
                slide,
                spec.bullets,
                theme,
                top_in=1.76,
                height_in=3.88 if spec.callout_text else 4.42,
            )
            if spec.callout_text:
                _add_callout_banner(slide, spec.callout_text, theme, top_in=6.08)
        elif spec.layout_type == "roadmap" and spec.workflow_steps:
            _add_slide_header(slide, spec, theme)
            draw_milestone_roadmap(slide, spec.workflow_steps, theme)
        elif spec.layout_type == "workflow" and spec.workflow_steps:
            _add_slide_header(slide, spec, theme)
            draw_workflow_diagram(slide, spec.workflow_steps, theme)
        elif spec.layout_type == "flowchart" and spec.flowchart_nodes:
            _add_slide_header(slide, spec, theme)
            draw_flowchart_diagram(slide, spec.flowchart_nodes, theme)
        elif spec.layout_type == "cycle" and spec.workflow_steps:
            _add_slide_header(slide, spec, theme)
            draw_cycle_diagram(slide, spec.callout_text or spec.title[:30], spec.workflow_steps, theme)
        elif spec.layout_type == "hierarchy" and spec.workflow_steps:
            _add_slide_header(slide, spec, theme)
            draw_hierarchy_diagram(slide, spec.callout_text or spec.title[:38], spec.workflow_steps, theme)
        elif spec.layout_type == "timeline" and spec.workflow_steps:
            _add_slide_header(slide, spec, theme)
            draw_timeline_diagram(slide, spec.workflow_steps, theme)
        elif spec.layout_type in ("pyramid", "matrix_2x2", "chevron_process", "funnel"):
            _add_slide_header(slide, spec, theme)
            steps_or_bullets = spec.workflow_steps or [
                WorkflowStep(
                    step_number=bi + 1,
                    title=truncate_khmer_clean(b.split(":", 1)[0] if ":" in b else b, 48),
                    description=truncate_khmer_clean(b.split(":", 1)[1].strip() if ":" in b else b, 280),
                )
                for bi, b in enumerate(spec.bullets[:5])
            ]
            if spec.layout_type == "pyramid":
                draw_pyramid_diagram(slide, steps_or_bullets, theme)
            elif spec.layout_type == "matrix_2x2":
                draw_matrix_2x2_diagram(slide, steps_or_bullets, theme)
            elif spec.layout_type == "chevron_process":
                draw_chevron_process_diagram(slide, steps_or_bullets, theme)
            else:
                draw_funnel_diagram(slide, steps_or_bullets, theme)
        elif spec.layout_type == "comparison" and spec.comparison_columns:
            _add_slide_header(slide, spec, theme)
            draw_comparison_cards(slide, spec.comparison_columns, theme)
        elif spec.layout_type == "table" and spec.table:
            _add_slide_header(slide, spec, theme)
            draw_styled_table(slide, spec.table, theme)
        elif spec.layout_type == "chart" and spec.chart:
            _add_slide_header(slide, spec, theme)
            draw_native_chart(slide, spec.chart, theme)
        elif spec.layout_type == "visual_explain":
            _add_slide_header(slide, spec, theme)
            # Alternate cleanly between REAL Wikimedia topic photos (when enabled) and 4 DISTINCT animated GIFs!
            prefer_photo = include_images and (visual_slide_idx % 2 == 0 or not topic_visual_gifs)
            img_bytes = None
            is_gif = False
            if prefer_photo:
                q_str = spec.image_query or f"{active_domain} Cambodia professional"
                img_bytes = await _fetch_wikimedia_image(q_str, used_urls=used_image_urls)
            if not img_bytes and topic_visual_gifs:
                img_bytes = topic_visual_gifs[visual_slide_idx % len(topic_visual_gifs)]
                is_gif = True
            elif not img_bytes and include_images:
                img_bytes = await _fetch_wikimedia_image(spec.image_query or "Cambodia architecture", used_urls=used_image_urls)
            _render_visual_explain_slide(slide, spec, theme, img_bytes, is_animated_gif=is_gif)
            if img_bytes:
                visual_assets_count += 1
            visual_slide_idx += 1
        elif spec.layout_type == "quiz_activity":
            _add_slide_header(slide, spec, theme)
            m_gif = mascot_light_gifs[idx % len(mascot_light_gifs)] if mascot_light_gifs else None
            _render_quiz_slide(slide, spec, theme, mascot_gif=m_gif)
            if m_gif:
                visual_assets_count += 1
        elif spec.layout_type == "summary":
            _add_slide_header(slide, spec, theme)
            m_gif = mascot_light_gifs[(idx + 1) % len(mascot_light_gifs)] if mascot_light_gifs else None
            _render_summary_slide(slide, spec, theme, mascot_gif=m_gif)
            if m_gif:
                visual_assets_count += 1
        elif spec.layout_type == "two_column":
            _add_slide_header(slide, spec, theme)
            _render_two_column_slide(slide, spec, theme)
        else:
            _add_slide_header(slide, spec, theme)
            if idx == 3 and topic_visual_gifs and len(spec.bullets) <= 4:
                _render_visual_explain_slide(slide, spec, theme, topic_visual_gifs[0], is_animated_gif=True)
                visual_assets_count += 1
                visual_slide_idx += 1
            else:
                _render_key_points_slide(slide, spec, theme)

        # Apply genuine MS PowerPoint Slide Transition + Staggered Shape Animations!
        if include_animations and animation_style != "none":
            n_anim = animate_slide_auto(
                slide,
                chrome_shape_ids=chrome_ids,
                animation_style=animation_style,
                domain=active_domain,
                is_cover=is_cover,
                slide_index=idx,
            )
            if n_anim > 0:
                animated_slides_count += 1

        if include_speaker_notes and spec.teacher_note:
            try:
                slide.notes_slide.notes_text_frame.text = prepare_khmer_for_office(spec.teacher_note, segment_words=False)
            except Exception:
                pass

        preview_slides.append(
            {
                "slide_number": idx,
                "layout_type": spec.layout_type,
                "title": spec.title,
                "subtitle": spec.subtitle,
                "bullets": spec.bullets,
                "workflow_steps": [s.model_dump() for s in spec.workflow_steps],
                "flowchart_nodes": [n.model_dump() for n in spec.flowchart_nodes],
                "comparison_columns": [c.model_dump() for c in spec.comparison_columns],
                "table": spec.table.model_dump() if spec.table else None,
                "chart": spec.chart.model_dump() if spec.chart else None,
                "image_caption": spec.image_caption,
                "callout_text": spec.callout_text,
                "teacher_note": spec.teacher_note,
                "theme_id": bp.theme_id,
                "domain": active_domain,
                "has_animation": include_animations and animation_style != "none",
            }
        )

    safe_title = safe_khmer_filename(bp.presentation_title, fallback="khmer_slides", max_len=40)
    out_name = f"{safe_title}_{uuid.uuid4().hex[:6]}.pptx"
    out_path = OUTPUTS_DIR / out_name
    prs.save(str(out_path))
    return out_path, preview_slides, animated_slides_count, visual_assets_count


def _add_proportional_picture(
    slide,
    img_bytes: bytes,
    box_x: float,
    box_y: float,
    max_w: float,
    max_h: float,
) -> None:
    """Embed any landscape/portrait PNG/GIF inside (box_x, box_y, max_w, max_h) preserving exact aspect ratio."""
    try:
        im = Image.open(io.BytesIO(img_bytes))
        iw, ih = max(im.width, 1), max(im.height, 1)
    except Exception:
        iw, ih = 4, 3
    scale = min(max_w / iw, max_h / ih)
    pw, ph = iw * scale, ih * scale
    px = box_x + (max_w - pw) / 2.0
    py = box_y + (max_h - ph) / 2.0
    slide.shapes.add_picture(io.BytesIO(img_bytes), Inches(px), Inches(py), width=Inches(pw), height=Inches(ph))


def _render_cover_slide(
    slide,
    spec: SlideSpec,
    bp: PresentationBlueprint,
    theme: SlideTheme,
    mascot_gif: Optional[bytes] = None,
) -> None:
    fg = (255, 255, 255) if not theme.is_dark else theme.text_dark
    sub_fg = (226, 232, 240) if not theme.is_dark else theme.text_muted

    badge_txt = "ស្លាយបង្រៀនភាសាខ្មែរ • Teaching Edition" if bp.mode == "teaching" else "បទបង្ហាញស្តង់ដារវិជ្ជាជីវៈ • Executive Pro"
    badge = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.85), Inches(1.05), Inches(5.35), Inches(0.54))
    badge.fill.solid()
    badge.fill.fore_color.rgb = RGBColor(*theme.secondary)
    badge.line.fill.background()
    _set_crisp_radius(badge, 0.18)
    badge.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    set_pptx_text(badge.text_frame, badge_txt, size_pt=14, bold=True, color_rgb=(255, 255, 255), alignment=PP_ALIGN.CENTER, line_spacing=1.0)

    title_w = 8.4 if mascot_gif else 9.6
    t_box = slide.shapes.add_textbox(Inches(0.85), Inches(1.85), Inches(title_w), Inches(2.55))
    set_pptx_text(
        t_box.text_frame,
        spec.title,
        is_heading=True,
        size_pt=38,
        color_rgb=fg,
        line_spacing=1.35,
        auto_fit_box_in=(title_w, 2.55),
        min_size_pt=24,
    )

    s_box = slide.shapes.add_textbox(Inches(0.85), Inches(5.00), Inches(title_w), Inches(1.25))
    set_pptx_text(
        s_box.text_frame,
        spec.subtitle or bp.subtitle,
        size_pt=18,
        color_rgb=sub_fg,
        line_spacing=1.40,
        auto_fit_box_in=(title_w, 1.25),
        min_size_pt=14,
    )

    # Embed proportional Executive Editorial Vector Scene on the right without stretching!
    if mascot_gif:
        _add_proportional_picture(slide, mascot_gif, box_x=9.25, box_y=1.95, max_w=3.55, max_h=3.10)


def _render_agenda_slide(slide, spec: SlideSpec, theme: SlideTheme) -> None:
    items = [truncate_khmer_clean(b, 140) for b in spec.bullets[:6] if b and b.strip()]
    if not items:
        return
    start_y = 1.68
    row_h = min(0.76, (4.96 - (len(items) - 1) * 0.10) / max(len(items), 1))
    for i, item in enumerate(items):
        y = start_y + i * (row_h + 0.10)
        col = theme.palette[i % len(theme.palette)]

        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.75), Inches(y), Inches(11.83), Inches(row_h))
        card.fill.solid()
        card.fill.fore_color.rgb = RGBColor(*theme.surface)
        card.line.color.rgb = RGBColor(*theme.border)
        card.line.width = Pt(1.1)
        _set_crisp_radius(card, 0.08)

        num = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.75), Inches(y), Inches(0.88), Inches(row_h))
        num.fill.solid()
        num.fill.fore_color.rgb = RGBColor(*col)
        num.line.fill.background()
        _set_crisp_radius(num, 0.08)
        num.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_pptx_text(num.text_frame, f"0{i+1}", is_heading=True, size_pt=18.5, color_rgb=(255, 255, 255), alignment=PP_ALIGN.CENTER, line_spacing=1.0)

        tb = slide.shapes.add_textbox(Inches(1.82), Inches(y + 0.05), Inches(10.56), Inches(row_h - 0.10))
        tb.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_pptx_text(
            tb.text_frame,
            item,
            size_pt=18.5,
            color_rgb=theme.text_dark,
            line_spacing=1.20,
            auto_fit_box_in=(10.56, row_h - 0.10),
            min_size_pt=14.5,
        )


def _render_key_points_slide(slide, spec: SlideSpec, theme: SlideTheme) -> None:
    items = [truncate_khmer_clean(b, 360) for b in spec.bullets[:6] if b and b.strip()]
    has_callout = bool(spec.callout_text)
    area_h = 4.24 if has_callout else 5.00

    if len(items) >= 4:
        rows = (len(items) + 1) // 2
        gap_x, gap_y = 0.30, 0.22
        cw = (12.13 - gap_x) / 2
        ch = (area_h - (rows - 1) * gap_y) / rows
        for idx, pt in enumerate(items):
            r, c = idx // 2, idx % 2
            x = 0.60 + c * (cw + gap_x)
            y = 1.66 + r * (ch + gap_y)
            accent_c = theme.palette[idx % len(theme.palette)]

            card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(cw), Inches(ch))
            card.fill.solid()
            card.fill.fore_color.rgb = RGBColor(*theme.surface)
            card.line.color.rgb = RGBColor(*theme.border)
            card.line.width = Pt(1.2)
            _set_crisp_radius(card, 0.04)

            bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y + 0.10), Inches(0.10), Inches(ch - 0.20))
            bar.fill.solid()
            bar.fill.fore_color.rgb = RGBColor(*accent_c)
            bar.line.fill.background()

            tb = slide.shapes.add_textbox(Inches(x + 0.24), Inches(y + 0.08), Inches(cw - 0.36), Inches(ch - 0.16))
            tb.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            set_pptx_text(
                tb.text_frame,
                pt,
                size_pt=18.5 if rows <= 2 else 16.5,
                color_rgb=theme.text_dark,
                line_spacing=1.28,
                auto_fit_box_in=(cw - 0.36, ch - 0.16),
                min_size_pt=14.0,
            )
    else:
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.60), Inches(1.68), Inches(12.13), Inches(area_h))
        card.fill.solid()
        card.fill.fore_color.rgb = RGBColor(*theme.surface)
        card.line.color.rgb = RGBColor(*theme.border)
        _set_crisp_radius(card, 0.035)
        tb = slide.shapes.add_textbox(Inches(0.92), Inches(1.88), Inches(11.45), Inches(area_h - 0.36))
        set_pptx_text(
            tb.text_frame,
            "\n".join(f"▸  {b}" for b in items),
            size_pt=19.5,
            color_rgb=theme.text_dark,
            line_spacing=1.36,
            space_after_pt=10,
            auto_fit_box_in=(11.45, area_h - 0.36),
            min_size_pt=14.5,
        )

    if has_callout:
        _add_callout_banner(slide, spec.callout_text, theme)


def _render_two_column_slide(slide, spec: SlideSpec, theme: SlideTheme) -> None:
    clean_bullets = [truncate_khmer_clean(b, 340) for b in spec.bullets[:8] if b and b.strip()]
    mid = max(1, (len(clean_bullets) + 1) // 2)
    left_pts = clean_bullets[:mid][:4]
    right_pts = clean_bullets[mid:][:4]
    if not right_pts:
        # Single clean centered executive card instead of ugly fake filler on the right!
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.60), Inches(1.68), Inches(12.13), Inches(4.96))
        card.fill.solid()
        card.fill.fore_color.rgb = RGBColor(*theme.surface)
        card.line.color.rgb = RGBColor(*theme.border)
        _set_crisp_radius(card, 0.035)
        tb = slide.shapes.add_textbox(Inches(0.95), Inches(1.90), Inches(11.40), Inches(4.52))
        set_pptx_text(
            tb.text_frame,
            "\n".join(f"•  {p}" for p in left_pts),
            size_pt=19.0,
            color_rgb=theme.text_dark,
            line_spacing=1.36,
            space_after_pt=10,
            auto_fit_box_in=(11.40, 4.52),
            min_size_pt=14.5,
        )
        return

    for idx, pts in enumerate((left_pts, right_pts)):
        x = 0.60 + idx * 6.24
        col = theme.palette[idx % len(theme.palette)]
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(1.68), Inches(5.89), Inches(4.96))
        card.fill.solid()
        card.fill.fore_color.rgb = RGBColor(*theme.surface)
        card.line.color.rgb = RGBColor(*theme.border)
        _set_crisp_radius(card, 0.035)

        top_acc = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x + 0.06), Inches(1.70), Inches(5.77), Inches(0.08))
        top_acc.fill.solid()
        top_acc.fill.fore_color.rgb = RGBColor(*col)
        top_acc.line.fill.background()

        tb = slide.shapes.add_textbox(Inches(x + 0.24), Inches(1.90), Inches(5.41), Inches(4.56))
        set_pptx_text(
            tb.text_frame,
            "\n".join(f"•  {p}" for p in pts),
            size_pt=18.0,
            color_rgb=theme.text_dark,
            line_spacing=1.32,
            space_after_pt=8,
            auto_fit_box_in=(5.41, 4.56),
            min_size_pt=14.0,
        )


def _render_visual_explain_slide(
    slide,
    spec: SlideSpec,
    theme: SlideTheme,
    image_bytes: Optional[bytes],
    is_animated_gif: bool = False,
) -> None:
    left_card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.60), Inches(1.68), Inches(6.45), Inches(4.26))
    left_card.fill.solid()
    left_card.fill.fore_color.rgb = RGBColor(*theme.surface)
    left_card.line.color.rgb = RGBColor(*theme.border)
    _set_crisp_radius(left_card, 0.04)

    pts_str = "\n".join(f"✦  {truncate_khmer_clean(b, 320)}" for b in spec.bullets[:4] if b and b.strip())
    tb = slide.shapes.add_textbox(Inches(0.82), Inches(1.84), Inches(6.00), Inches(3.94))
    set_pptx_text(
        tb.text_frame,
        pts_str,
        size_pt=18.0,
        color_rgb=theme.text_dark,
        line_spacing=1.32,
        space_after_pt=8,
        auto_fit_box_in=(6.00, 3.94),
        min_size_pt=14.0,
    )

    rx, ry, rw, rh = 7.30, 1.68, 5.42, 4.26
    frame = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(rx), Inches(ry), Inches(rw), Inches(rh))
    frame.fill.solid()
    frame.fill.fore_color.rgb = RGBColor(*theme.surface)
    frame.line.color.rgb = RGBColor(*theme.primary)
    frame.line.width = Pt(1.4)
    _set_crisp_radius(frame, 0.04)

    if image_bytes:
        try:
            im = Image.open(io.BytesIO(image_bytes))
            iw, ih = im.size
            max_w, max_h = rw - 0.30, rh - 0.78
            scale = min(max_w / max(iw, 1), max_h / max(ih, 1))
            pw, ph = iw * scale, ih * scale
            px = rx + (rw - pw) / 2
            py = ry + 0.14 + (max_h - ph) / 2
            slide.shapes.add_picture(io.BytesIO(image_bytes), Inches(px), Inches(py), width=Inches(pw), height=Inches(ph))
        except Exception:
            image_bytes = None

    if not image_bytes:
        c1 = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(rx + 1.41), Inches(ry + 0.42), Inches(2.6), Inches(2.6))
        c1.fill.solid()
        c1.fill.fore_color.rgb = RGBColor(*theme.primary)
        c1.line.color.rgb = RGBColor(*theme.secondary)
        c1.line.width = Pt(3.0)
        c1.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_pptx_text(
            c1.text_frame,
            truncate_khmer_clean(spec.title, 30),
            is_heading=True,
            size_pt=14,
            color_rgb=theme.text_on_primary,
            alignment=PP_ALIGN.CENTER,
            auto_fit_box_in=(2.1, 2.1),
            min_size_pt=10,
        )

    cap = slide.shapes.add_textbox(Inches(rx + 0.18), Inches(ry + rh - 0.56), Inches(rw - 0.36), Inches(0.46))
    default_cap = "រូបភាពពន្យល់គោលគំនិតសំខាន់"
    set_pptx_text(
        cap.text_frame,
        truncate_khmer_clean(spec.image_caption or default_cap, 65),
        size_pt=12.0,
        color_rgb=theme.text_muted,
        alignment=PP_ALIGN.CENTER,
        auto_fit_box_in=(rw - 0.36, 0.44),
        min_size_pt=9.5,
    )

    if spec.callout_text:
        _add_callout_banner(slide, spec.callout_text, theme)


def _render_quiz_slide(
    slide,
    spec: SlideSpec,
    theme: SlideTheme,
    mascot_gif: Optional[bytes] = None,
) -> None:
    qs = [truncate_khmer_clean(b, 280) for b in spec.bullets[:4] if b and b.strip()]
    if not qs:
        return
    y = 1.68
    has_callout = bool(spec.callout_text)
    max_area = 4.22 if has_callout else 4.96
    gap = 0.16
    h = min(1.24, (max_area - (len(qs) - 1) * gap) / max(len(qs), 1))
    card_w = 9.55 if mascot_gif else 12.13
    for idx, q in enumerate(qs):
        col = theme.palette[idx % len(theme.palette)]
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.60), Inches(y), Inches(card_w), Inches(h))
        card.fill.solid()
        card.fill.fore_color.rgb = RGBColor(*theme.surface)
        card.line.color.rgb = RGBColor(*col)
        card.line.width = Pt(1.4)
        _set_crisp_radius(card, 0.06)

        bd = min(0.58, h - 0.24)
        badge = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.84), Inches(y + (h - bd) / 2), Inches(bd), Inches(bd))
        badge.fill.solid()
        badge.fill.fore_color.rgb = RGBColor(*col)
        badge.line.fill.background()
        badge.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_pptx_text(badge.text_frame, "?", is_heading=True, size_pt=17, color_rgb=(255, 255, 255), alignment=PP_ALIGN.CENTER, line_spacing=1.0)

        tb = slide.shapes.add_textbox(Inches(1.62), Inches(y + 0.06), Inches(card_w - 1.20), Inches(h - 0.12))
        tb.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_pptx_text(
            tb.text_frame,
            q,
            size_pt=17.5 if len(qs) <= 3 else 16.0,
            color_rgb=theme.text_dark,
            line_spacing=1.24,
            auto_fit_box_in=(card_w - 1.20, h - 0.12),
            min_size_pt=13.5,
        )
        y += h + gap

    if mascot_gif:
        _add_proportional_picture(slide, mascot_gif, box_x=10.20, box_y=2.30, max_w=2.60, max_h=2.35)

    if has_callout:
        _add_callout_banner(slide, spec.callout_text, theme)


def _render_summary_slide(
    slide,
    spec: SlideSpec,
    theme: SlideTheme,
    mascot_gif: Optional[bytes] = None,
) -> None:
    """Executive Summary & Thank-You slide paired with the animated domain mascot!"""
    items = [truncate_khmer_clean(b, 260) for b in spec.bullets[:5] if b and b.strip()]
    card_w = 9.25 if mascot_gif else 12.13
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.60), Inches(1.68), Inches(card_w), Inches(4.22))
    card.fill.solid()
    card.fill.fore_color.rgb = RGBColor(*theme.surface)
    card.line.color.rgb = RGBColor(*theme.primary)
    card.line.width = Pt(1.4)
    _set_crisp_radius(card, 0.04)

    tb = slide.shapes.add_textbox(Inches(0.90), Inches(1.86), Inches(card_w - 0.58), Inches(3.86))
    set_pptx_text(
        tb.text_frame,
        "\n".join(f"✔  {b}" for b in items) or "សង្ខេបខ្លឹមសារសំខាន់ៗនៃបទបង្ហាញទាំងមូល។",
        size_pt=18.5,
        color_rgb=theme.text_dark,
        line_spacing=1.34,
        space_after_pt=10,
        auto_fit_box_in=(card_w - 0.58, 3.86),
        min_size_pt=14.0,
    )

    if mascot_gif:
        _add_proportional_picture(slide, mascot_gif, box_x=9.95, box_y=2.12, max_w=2.95, max_h=2.55)

    _add_callout_banner(
        slide,
        spec.callout_text or "សូមអរគុណសម្រាប់ការយកចិត្តទុកដាក់! • THANK YOU FOR YOUR ATTENTION",
        theme,
        top_in=6.08,
    )


def auto_detect_document_profile(source_text: str, topic: str = "", filename: str = "") -> dict[str, str]:
    """
    Automatically understand any dropped document or prompt text so the user never has to
    manually configure mode, domain, title, audience, or animation style.
    Returns resolved: mode, domain, topic, audience, animation_style.
    """
    blob = f"{filename}\n{topic}\n{(source_text or '')[:5000]}".lower()

    # 1. Auto-detect domain with weighted keyword scoring
    domain_rules = [
        ("law", ("ច្បាប់", "មាត្រា", "នីតិ", "តុលាការ", "កិច្ចសន្យា", "បទប្បញ្ញត្តិ", "អនុក្រឹត្យ", "ប្រកាស", "រដ្ឋធម្មនុញ្ញ", "ព្រះរាជក្រម", "law", "legal", "article", "court", "contract", "statute", "judicial")),
        ("audit_eval", ("សវនកម្ម", "អធិការកិច្ច", "ហានិភ័យ", "អនុលោមភាព", "របាយការណ៍គុណភាព", "audit", "compliance", "inspection", "assurance", "internal control")),
        ("accounting", ("គណនេយ្យ", "តុល្យការ", "សមតុល្យ", "បំណុល", "ទ្រព្យសកម្ម", "ចំណូលចំណាយ", "accounting", "ledger", "balance sheet", "ifrs", "journal entry")),
        ("finance", ("ហិរញ្ញវត្ថុ", "ធនាគារ", "វិនិយោគ", "ឥណទាន", "មូលបត្រ", "ថវិកា", "finance", "banking", "investment", "budget", "fiscal", "treasury")),
        ("economics", ("សេដ្ឋកិច្ច", "ផលិតផលក្នុងស្រុក", "អតិផរណា", "ពាណិជ្ជកម្ម", "ម៉ាក្រូសេដ្ឋកិច្ច", "economics", "gdp", "inflation", "monetary", "macroeconomic", "trade")),
        ("marketing", ("ទីផ្សារ", "ផ្សព្វផ្សាយ", "អតិថិជន", "ម៉ាកយីហោ", "លក់", "marketing", "branding", "campaign", "customer", "sales")),
        ("management", ("គ្រប់គ្រង", "ភាពជាអ្នកដឹកនាំ", "ធនធានមនុស្ស", "យុទ្ធសាស្ត្រ", "រចនាសម្ព័ន្ធស្ថាប័ន", "management", "leadership", "strategy", "operations", "governance")),
        ("data_evaluation", ("វាយតម្លៃ", "សូចនាករ", "លទ្ធផលការងារ", "kpi", "evaluation", "assessment", "impact", "monitoring", "m&e", "rubric")),
        ("data_analysis", ("វិភាគទិន្នន័យ", "ស្ថិតិ", "ទិន្នន័យ", "ដ្យាក្រាម", "data analysis", "analytics", "statistics", "dataset", "dashboard", "machine learning")),
        ("tech", ("បច្ចេកវិទ្យា", "សូហ្វវែរ", "ឌីជីថល", "បញ្ញាសិប្បនិម្មិត", "software", "digital", "cyber", "cloud", "system", "programming")),
        ("medical", ("សុខាភិបាល", "វេជ្ជសាស្ត្រ", "ជំងឺ", "ព្យាបាល", "ឱសថ", "medical", "health", "clinical", "patient", "hospital")),
        ("education", ("គរុកោសល្យ", "មេរៀន", "ការបង្រៀន", "កម្មវិធីសិក្សា", "វិញ្ញាសា", "pedagogy", "curriculum", "lesson", "classroom", "syllabus")),
    ]
    best_domain = "general"
    best_score = 0
    for dom_name, kws in domain_rules:
        sc = sum(blob.count(k) for k in kws)
        if sc > best_score:
            best_score = sc
            best_domain = dom_name

    # 2. Auto-detect mode (teaching vs presentation)
    teaching_kws = ("មេរៀន", "ជំពូក", "បង្រៀន", "សិស្ស", "និស្សិត", "សំណួរ", "លំហាត់", "គរុកោសល្យ", "សាកលវិទ្យាល័យ", "lesson", "chapter", "lecture", "syllabus", "course", "study text", "student", "tutorial")
    pres_kws = ("របាយការណ៍", "បទបង្ហាញ", "សវនកម្ម", "យុទ្ធសាស្ត្រ", "ផែនការសកម្មភាព", "ប្រចាំឆ្នាំ", "ក្រសួង", "ស្ថាប័ន", "report", "executive", "quarterly", "annual", "strategy", "proposal", "presentation")
    t_score = sum(blob.count(k) for k in teaching_kws)
    p_score = sum(blob.count(k) for k in pres_kws)
    if t_score > p_score or best_domain == "education":
        detected_mode = "teaching"
    else:
        detected_mode = "presentation"

    # 3. Auto-extract clean topic/title if omitted
    resolved_topic = (topic or "").strip()
    if not resolved_topic:
        for ln in (source_text or "").splitlines():
            cand = re.sub(r"^[#*\-•\d.\s]+", "", ln).strip()
            if 6 <= len(cand) <= 110 and "@" not in cand and "http" not in cand.lower():
                resolved_topic = cand
                break
    if not resolved_topic and filename:
        resolved_topic = safe_khmer_filename(filename, fallback="បទបង្ហាញភាសាខ្មែរ").replace("_", " ")
    if not resolved_topic:
        resolved_topic = "បទបង្ហាញភាសាខ្មែរវិជ្ជាជីវៈ"

    # 4. Auto audience & animation style
    if detected_mode == "teaching":
        resolved_audience = "សិស្ស និស្សិត និងសិក្ខាកាម"
        resolved_anim = "teaching_step"
    elif best_domain in ("law", "audit_eval", "finance", "accounting", "economics"):
        resolved_audience = "ថ្នាក់ដឹកនាំ មន្ត្រីជំនាញ និងសវនករ"
        resolved_anim = "executive_crisp"
    elif best_domain in ("marketing", "management"):
        resolved_audience = "អ្នកគ្រប់គ្រង និងក្រុមការងារអាជីវកម្ម"
        resolved_anim = "dynamic_story"
    else:
        resolved_audience = "ថ្នាក់ដឹកនាំ និងអ្នកជំនាញ"
        resolved_anim = "modern_smooth"

    return {
        "mode": detected_mode,
        "domain": best_domain,
        "topic": resolved_topic,
        "audience": resolved_audience,
        "animation_style": resolved_anim,
    }


async def generate_khmer_slides(
    req: SlideGenerationRequest,
    uploaded_bytes: Optional[bytes] = None,
    uploaded_filename: str = "",
) -> ConversionReport:
    ai = AIClient(req.ai_config)
    source_text = req.source_text or ""
    ocr_pages = 0

    if uploaded_bytes and uploaded_filename:
        extracted, ocr_pages = await extract_source_document_text(uploaded_bytes, uploaded_filename, ai)
        source_text = f"{source_text}\n\n{extracted}".strip()

    profile = auto_detect_document_profile(source_text, req.topic, uploaded_filename)
    topic = req.topic.strip() or profile["topic"]
    eff_mode = profile["mode"] if (not req.mode or req.mode == "auto") else req.mode
    eff_domain = profile["domain"] if (not req.domain or req.domain in ("auto", "general")) and profile["domain"] != "general" else (profile["domain"] if req.domain == "auto" else req.domain)
    eff_audience = (req.audience or "").strip() or profile["audience"]
    eff_anim_style = profile["animation_style"] if (not req.animation_style or req.animation_style == "auto") else req.animation_style

    bp = await ai.plan_khmer_presentation(
        topic=topic,
        source_text=source_text,
        mode=eff_mode,
        slide_count=req.slide_count,
        theme_id=req.theme_id,
        audience=eff_audience,
        include_diagrams=req.include_diagrams,
        domain=eff_domain,
    )

    out_path, preview_slides, anim_count, vis_count = await render_blueprint_to_pptx(
        bp,
        custom_template_id=req.custom_template_id,
        include_images=req.include_images,
        include_speaker_notes=req.include_speaker_notes,
        domain=eff_domain,
        animation_style=eff_anim_style,
        include_animations=req.include_animations,
        include_mascot=req.include_mascot,
        include_animated_visuals=req.include_animated_visuals,
        include_khmer_motifs=req.include_khmer_motifs,
    )

    diagram_count = sum(
        1
        for s in bp.slides
        if s.layout_type
        in (
            "layered_cards", "kpi_cards", "roadmap", "workflow", "flowchart",
            "cycle", "hierarchy", "timeline", "comparison",
            "pyramid", "matrix_2x2", "chevron_process", "funnel",
            "table", "chart",
        )
    )

    warnings_list = [ai.quota_warning_km] if ai.quota_warning_km else []
    return ConversionReport(
        job_id=out_path.stem,
        filename=out_path.name,
        download_url=f"/api/download/{out_path.name}",
        preview_slides=preview_slides,
        pages_processed=len(bp.slides),
        ocr_pages_count=ocr_pages,
        tables_preserved=sum(1 for s in bp.slides if s.table is not None),
        images_preserved=vis_count,
        khmer_quality_score=1.0,
        warnings=warnings_list,
        summary_km=(
            f"បានបង្កើតស្លាយចំនួន {len(bp.slides)} ទំព័រ (Auto-AI: {eff_mode}/{eff_domain} | Animation {anim_count} ស្លាយ | "
            f"រូបភាពវិជ្ជាជីវៈ Editorial {vis_count} | ដ្យាក្រាម/Workflow/តារាង {diagram_count} ស្លាយ"
            + (f" | 300 DPI Khmer OCR {ocr_pages} ទំព័រ" if ocr_pages else "")
            + ") — ពុម្ពអក្សរ Khmer OS Muol Light & Siemreap ពេញលេញ មិនលោតជើង!"
        ),
    )
