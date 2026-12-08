"""
True Custom PowerPoint (.pptx) Template Cloner Engine v3.0 PRO
==============================================================
Preserves 100% of a user-uploaded `.pptx` template's visual design — backgrounds,
embedded logos, vector ornaments, gradients, frames, and layout geometry — while:
  1. Dynamically CLONING template slides to match ANY required slide count (whether the
     template has 5 slides and the lesson needs 25 slides, or vice-versa!).
  2. Replacing ONLY the text inside the template's text shapes with normalized Khmer
     content using Khmer OS Muol Light (titles) & Khmer OS Siemreap (body) + `<a:cs>` XML.
  3. Clearing leftover demo placeholder text so zero "Lorem ipsum" remains.
  4. Drawing crisp native Khmer Workflow / Flowchart / Comparison / Table / Chart visuals
     inside the content area when a slide calls for a diagram, keeping the template's
     header, background, and logo intact!
"""

from __future__ import annotations

import copy
import uuid
from pathlib import Path
from typing import Any, Optional

from lxml import etree
from pptx import Presentation
from pptx.util import Inches

from ..config import OUTPUTS_DIR, TEMPLATES_DIR
from ..core.khmer_integrity import prepare_khmer_for_office, safe_khmer_filename
from ..core.openxml_khmer import set_pptx_text
from ..models.schemas import PresentationBlueprint, SlideSpec
from .animation_engine import apply_slide_transition
from .diagram_engine import (
    draw_comparison_cards,
    draw_cycle_diagram,
    draw_flowchart_diagram,
    draw_hierarchy_diagram,
    draw_kpi_khmer_cards,
    draw_layered_callout_cards,
    draw_milestone_roadmap,
    draw_native_chart,
    draw_styled_table,
    draw_timeline_diagram,
    draw_workflow_diagram,
)
from .template_engine import get_theme

_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_R_ATTRS = (f"{{{_REL_NS}}}embed", f"{{{_REL_NS}}}link", f"{{{_REL_NS}}}id")


def _clone_slide_exact(prs: Presentation, src_slide):
    """
    Deep-clone a PowerPoint slide including its exact layout, custom background XML,
    all vector shapes, and all embedded image/media relationships.
    """
    new_slide = prs.slides.add_slide(src_slide.slide_layout)

    # Clear default blank placeholder elements inherited from layout so we don't duplicate
    new_spTree = new_slide.shapes._spTree
    for child in list(new_spTree):
        tag_local = etree.QName(child).localname
        if tag_local not in ("nvGrpSpPr", "grpSpPr"):
            new_spTree.remove(child)

    # Copy relationships from src_slide -> new_slide (images, drawings, etc.) and build rId map
    rid_map: dict[str, str] = {}
    for rel in src_slide.part.rels.values():
        # Skip slideLayout / notesSlide / comments relationships
        if any(skip in rel.reltype for skip in ("slideLayout", "notesSlide", "comments", "tags")):
            continue
        try:
            if rel.is_external:
                new_rid = new_slide.part.rels.get_or_add_ext_rel(rel.reltype, rel.target_ref)
            else:
                new_rid = new_slide.part.relate_to(rel.target_part, rel.reltype)
            rid_map[rel.rId] = new_rid
        except Exception:
            pass

    def _remap_rids(elem):
        for node in elem.iter():
            for attr in _R_ATTRS:
                old_val = node.get(attr)
                if old_val and old_val in rid_map:
                    node.set(attr, rid_map[old_val])

    # Clone custom slide background (<p:bg>) if the source slide defines one
    src_cSld = src_slide._element.cSld
    new_cSld = new_slide._element.cSld
    src_bg = src_cSld.find("{http://schemas.openxmlformats.org/presentationml/2006/main}bg")
    if src_bg is not None:
        existing_bg = new_cSld.find("{http://schemas.openxmlformats.org/presentationml/2006/main}bg")
        if existing_bg is not None:
            new_cSld.remove(existing_bg)
        bg_copy = copy.deepcopy(src_bg)
        _remap_rids(bg_copy)
        new_cSld.insert(0, bg_copy)

    # Deep-copy every shape element from src_slide's spTree
    for child in src_slide.shapes._spTree:
        tag_local = etree.QName(child).localname
        if tag_local in ("nvGrpSpPr", "grpSpPr"):
            continue
        el_copy = copy.deepcopy(child)
        _remap_rids(el_copy)
        new_spTree.append(el_copy)

    return new_slide


def _extract_shape_font_style(shape) -> tuple[float, tuple[int, int, int]]:
    """Inspect existing font size and RGB color of a template text shape so we preserve its palette!"""
    size_pt = 16.0
    color_rgb = (30, 41, 59)
    try:
        for p in shape.text_frame.paragraphs:
            for r in p.runs:
                if r.font.size:
                    size_pt = max(12.0, min(42.0, r.font.size.pt))
                if r.font.color and r.font.color.type is not None and r.font.color.rgb is not None:
                    c = r.font.color.rgb
                    color_rgb = (c[0], c[1], c[2])
                return size_pt, color_rgb
    except Exception:
        pass
    return size_pt, color_rgb


def _clear_text_frame(tf) -> None:
    for idx in range(len(tf.paragraphs) - 1, 0, -1):
        p_el = tf.paragraphs[idx]._p
        p_el.getparent().remove(p_el)
    if tf.paragraphs:
        tf.paragraphs[0].text = ""


def _replace_template_slide_text(slide, spec: SlideSpec, is_cover: bool, fallback_theme) -> None:
    """
    Replace ONLY text in cloned template shapes while keeping 100% of template design,
    backgrounds, logos, and shape positions intact!
    """
    text_shapes = []
    for shp in slide.shapes:
        if not shp.has_text_frame:
            continue
        txt = (shp.text_frame.text or "").strip()
        # Keep tiny single-digit slide number badges or ultra-short brand tags intact only if numeric
        w_in = shp.width / 914400.0 if shp.width else 0.0
        h_in = shp.height / 914400.0 if shp.height else 0.0
        if w_in < 0.5 or h_in < 0.2:
            continue
        # Ignore footer slide-number boxes (tiny bottom-right boxes)
        top_in = shp.top / 914400.0 if shp.top else 0.0
        if top_in > 6.75 and w_in < 1.5 and txt.isdigit():
            _clear_text_frame(shp.text_frame)
            set_pptx_text(shp.text_frame, str(spec.slide_number), size_pt=10, color_rgb=fallback_theme.text_muted)
            continue
        text_shapes.append((top_in, shp.left / 914400.0 if shp.left else 0.0, w_in, h_in, shp))

    # Sort top-to-bottom, left-to-right
    text_shapes.sort(key=lambda t: (round(t[0], 1), round(t[1], 1)))

    if not text_shapes:
        return

    # 1. Title shape = topmost sufficiently wide text box
    _, _, tw, th, title_shp = text_shapes[0]
    orig_sz, orig_rgb = _extract_shape_font_style(title_shp)
    _clear_text_frame(title_shp.text_frame)
    set_pptx_text(
        title_shp.text_frame,
        spec.title,
        is_heading=True,
        size_pt=max(orig_sz, 32.0 if is_cover else 24.0),
        color_rgb=orig_rgb,
        line_spacing=1.25,
        auto_fit_box_in=(tw, th),
        min_size_pt=16.0,
    )

    remaining_shapes = text_shapes[1:]
    has_diagram = (
        (spec.layout_type == "layered_cards" and bool(spec.bullets))
        or (spec.layout_type == "kpi_cards" and bool(spec.bullets))
        or (spec.layout_type == "roadmap" and bool(spec.workflow_steps))
        or (spec.layout_type == "workflow" and bool(spec.workflow_steps))
        or (spec.layout_type == "flowchart" and bool(spec.flowchart_nodes))
        or (spec.layout_type == "cycle" and bool(spec.workflow_steps))
        or (spec.layout_type == "hierarchy" and bool(spec.workflow_steps))
        or (spec.layout_type == "timeline" and bool(spec.workflow_steps))
        or (spec.layout_type == "comparison" and bool(spec.comparison_columns))
        or (spec.layout_type == "table" and spec.table is not None)
        or (spec.layout_type == "chart" and spec.chart is not None)
    )

    if is_cover:
        # Fill subtitle into second shape, callout into third, clear any leftover demo text
        for i, (_, _, bw, bh, shp) in enumerate(remaining_shapes):
            osz, orgb = _extract_shape_font_style(shp)
            _clear_text_frame(shp.text_frame)
            if i == 0 and spec.subtitle:
                set_pptx_text(shp.text_frame, spec.subtitle, size_pt=max(osz, 16.0), color_rgb=orgb, auto_fit_box_in=(bw, bh), min_size_pt=12.0)
            elif i == 1 and spec.callout_text:
                set_pptx_text(shp.text_frame, spec.callout_text, size_pt=max(osz, 13.0), color_rgb=orgb, auto_fit_box_in=(bw, bh), min_size_pt=10.5)
        return

    # If this slide has a rich native diagram, keep the template's header/background/logo,
    # clear old demo body text boxes below the title, and draw the native diagram cleanly!
    if has_diagram:
        for _, _, bw, bh, shp in remaining_shapes:
            top_in = shp.top / 914400.0 if shp.top else 0.0
            if top_in < 1.55 and spec.subtitle:
                osz, orgb = _extract_shape_font_style(shp)
                _clear_text_frame(shp.text_frame)
                set_pptx_text(shp.text_frame, spec.subtitle, size_pt=max(osz, 14.0), color_rgb=orgb, auto_fit_box_in=(bw, bh), min_size_pt=11.0)
                spec_sub_used = True
            else:
                _clear_text_frame(shp.text_frame)

        if spec.layout_type == "layered_cards" and spec.bullets:
            draw_layered_callout_cards(slide, spec.bullets, fallback_theme, top_in=1.85, height_in=4.80)
        elif spec.layout_type == "kpi_cards" and spec.bullets:
            draw_kpi_khmer_cards(slide, spec.bullets, fallback_theme, top_in=2.05, height_in=4.05)
        elif spec.layout_type == "roadmap" and spec.workflow_steps:
            draw_milestone_roadmap(slide, spec.workflow_steps, fallback_theme, top_in=1.95, height_in=4.55)
        elif spec.layout_type == "workflow" and spec.workflow_steps:
            draw_workflow_diagram(slide, spec.workflow_steps, fallback_theme, top_in=1.95, height_in=4.55)
        elif spec.layout_type == "flowchart" and spec.flowchart_nodes:
            draw_flowchart_diagram(slide, spec.flowchart_nodes, fallback_theme, top_in=1.90, height_in=4.70)
        elif spec.layout_type == "cycle" and spec.workflow_steps:
            draw_cycle_diagram(slide, spec.callout_text or spec.title[:30], spec.workflow_steps, fallback_theme, top_in=1.80)
        elif spec.layout_type == "hierarchy" and spec.workflow_steps:
            draw_hierarchy_diagram(slide, spec.callout_text or spec.title[:38], spec.workflow_steps, fallback_theme, top_in=1.90)
        elif spec.layout_type == "timeline" and spec.workflow_steps:
            draw_timeline_diagram(slide, spec.workflow_steps, fallback_theme, top_in=1.95)
        elif spec.layout_type == "comparison" and spec.comparison_columns:
            draw_comparison_cards(slide, spec.comparison_columns, fallback_theme, top_in=1.90, height_in=4.70)
        elif spec.layout_type == "table" and spec.table:
            draw_styled_table(slide, spec.table, fallback_theme, top_in=1.95, height_in=4.55)
        elif spec.layout_type == "chart" and spec.chart:
            draw_native_chart(slide, spec.chart, fallback_theme, top_in=1.95, height_in=4.60)
        return

    # Standard text/content slide inside the user's template: distribute bullets across template boxes!
    bullets = list(spec.bullets)
    if not bullets and spec.subtitle:
        bullets = [spec.subtitle]

    if not remaining_shapes:
        # Template slide had only a title box -> add clean Khmer body textbox below title
        tb = slide.shapes.add_textbox(Inches(0.8), Inches(1.85), Inches(11.7), Inches(4.8))
        set_pptx_text(
            tb.text_frame,
            "\n".join(f"•  {b}" for b in bullets),
            size_pt=17.0,
            color_rgb=fallback_theme.text_dark,
            line_spacing=1.45,
            space_after_pt=10,
            auto_fit_box_in=(11.7, 4.8),
            min_size_pt=12.5,
        )
        return

    # If first remaining box is a narrow subtitle strip right under title, put subtitle there
    body_shapes = list(remaining_shapes)
    if len(body_shapes) >= 2 and body_shapes[0][3] < 0.85 and spec.subtitle:
        _, _, sw, sh, sub_shp = body_shapes.pop(0)
        osz, orgb = _extract_shape_font_style(sub_shp)
        _clear_text_frame(sub_shp.text_frame)
        set_pptx_text(sub_shp.text_frame, spec.subtitle, size_pt=max(osz, 14.5), color_rgb=orgb, auto_fit_box_in=(sw, sh), min_size_pt=11.5)

    # Distribute bullets evenly across the template's body boxes (e.g., 1 main box or 2-3 card boxes!)
    num_boxes = len(body_shapes)
    if num_boxes == 1:
        _, _, bw, bh, shp = body_shapes[0]
        osz, orgb = _extract_shape_font_style(shp)
        _clear_text_frame(shp.text_frame)
        set_pptx_text(
            shp.text_frame,
            "\n".join(f"•  {b}" for b in bullets),
            size_pt=max(osz, 16.5),
            color_rgb=orgb,
            line_spacing=1.45,
            space_after_pt=10,
            auto_fit_box_in=(bw, bh),
            min_size_pt=12.0,
        )
    else:
        # Spread bullets across multi-box template cards!
        for b_idx, (_, _, bw, bh, shp) in enumerate(body_shapes):
            osz, orgb = _extract_shape_font_style(shp)
            _clear_text_frame(shp.text_frame)
            if b_idx < len(bullets):
                chunk_pts = [bullets[i] for i in range(b_idx, len(bullets), num_boxes)]
                text_out = chunk_pts[0] if len(chunk_pts) == 1 else "\n".join(f"•  {p}" for p in chunk_pts)
                set_pptx_text(
                    shp.text_frame,
                    text_out,
                    size_pt=max(osz, 15.0),
                    color_rgb=orgb,
                    line_spacing=1.38,
                    auto_fit_box_in=(bw, bh),
                    min_size_pt=11.0,
                )


def render_blueprint_into_custom_template(
    bp: PresentationBlueprint,
    custom_template_id: str,
    include_speaker_notes: bool = True,
    domain: str = "general",
    animation_style: str = "modern_smooth",
) -> tuple[Path, list[dict[str, Any]]]:
    """
    True Template Cloning pipeline:
    Preserves the user's exact `.pptx` template slides, cloning & expanding slides dynamically
    to fit ANY number of slides in `bp`, replacing ONLY the text in Khmer OS Muol Light & Siemreap!
    """
    tpl_path = TEMPLATES_DIR / f"{custom_template_id}.pptx"
    if not tpl_path.exists():
        raise FileNotFoundError(f"Custom template '{custom_template_id}' not found.")

    prs = Presentation(str(tpl_path))
    orig_slides = list(prs.slides)
    orig_count = len(orig_slides)
    if orig_count == 0:
        raise ValueError("Uploaded template has 0 slides.")

    theme = get_theme(bp.theme_id)

    # Map template slide roles — prefer clean text-based slides without embedded charts/tables for cloning
    cover_src = orig_slides[0]
    closing_src = orig_slides[-1] if orig_count >= 3 else orig_slides[0]
    middle_slides = orig_slides[1:-1] if orig_count >= 3 else (orig_slides[1:] if orig_count == 2 else [orig_slides[0]])
    clean_middle = [
        s for s in middle_slides
        if not any(sh.has_chart or sh.has_table for sh in s.shapes)
        and sum(1 for sh in s.shapes if sh.has_text_frame) >= 2
    ]
    content_pool = clean_middle if clean_middle else middle_slides

    preview_slides: list[dict[str, Any]] = []
    total_target = len(bp.slides)

    for idx, spec in enumerate(bp.slides, start=1):
        is_cover = spec.layout_type == "cover" or idx == 1
        is_closing = (idx == total_target and spec.layout_type == "summary" and total_target >= 3)

        if is_cover:
            src_slide = cover_src
        elif is_closing:
            src_slide = closing_src
        else:
            src_slide = content_pool[(idx - 2) % len(content_pool)]

        cloned = _clone_slide_exact(prs, src_slide)
        _replace_template_slide_text(cloned, spec, is_cover=is_cover, fallback_theme=theme)

        if animation_style != "none":
            apply_slide_transition(cloned, transition_type="fade" if is_cover else "push", speed="med")

        if include_speaker_notes and spec.teacher_note:
            try:
                cloned.notes_slide.notes_text_frame.text = prepare_khmer_for_office(spec.teacher_note, segment_words=False)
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
            }
        )

    # Remove the original `orig_count` demo slides from the beginning, leaving ONLY our newly cloned slides!
    xml_slides = prs.slides._sldIdLst
    for sld_id in list(xml_slides)[:orig_count]:
        rId = sld_id.rId
        prs.part.drop_rel(rId)
        xml_slides.remove(sld_id)

    safe_title = safe_khmer_filename(bp.presentation_title, fallback="khmer_slides", max_len=40)
    out_name = f"{safe_title}_tpl_{uuid.uuid4().hex[:6]}.pptx"
    out_path = OUTPUTS_DIR / out_name
    prs.save(str(out_path))
    return out_path, preview_slides
