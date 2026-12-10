"""
Native PowerPoint Vector Diagram, Workflow, Flowchart & Chart Engine
====================================================================
Draws crisp, 100% editable native PowerPoint shapes, connectors, workflows,
flowcharts, cycles, hierarchies, timelines, comparison cards, tables, and charts —
every single text run protected with Khmer Integrity & OpenXML `<a:cs>` tags
(Khmer OS Muol Light for titles, Khmer OS Siemreap for body).
"""

from __future__ import annotations

import math
from typing import Optional

from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from ..core.khmer_integrity import truncate_khmer_clean
from ..core.openxml_khmer import (
    FONT_KHMER_BODY,
    FONT_KHMER_HEADING,
    set_pptx_khmer_font,
    set_pptx_text,
)
from ..models.schemas import (
    ChartData,
    ComparisonColumn,
    FlowchartNode,
    TableData,
    WorkflowStep,
)
from .template_engine import SlideTheme


def _set_crisp_radius(shape, radius: float = 0.04) -> None:
    """Replace PowerPoint's ugly giant default corner radius (0.167) with crisp executive corners."""
    try:
        if len(shape.adjustments) > 0:
            shape.adjustments[0] = radius
    except Exception:
        pass


def _style_card(
    shape,
    fill_rgb: tuple[int, int, int],
    border_rgb: Optional[tuple[int, int, int]] = None,
    border_pt: float = 1.0,
    corner_radius: Optional[float] = 0.04,
) -> None:
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(*fill_rgb)
    if border_rgb is not None:
        shape.line.color.rgb = RGBColor(*border_rgb)
        shape.line.width = Pt(border_pt)
    else:
        shape.line.fill.background()
    if corner_radius is not None and getattr(shape, "auto_shape_type", None) == MSO_SHAPE.ROUNDED_RECTANGLE:
        _set_crisp_radius(shape, corner_radius)


def _add_arrow(slide, left_in: float, top_in: float, width_in: float, height_in: float, color_rgb, direction="right"):
    shape_map = {
        "right": MSO_SHAPE.RIGHT_ARROW,
        "down": MSO_SHAPE.DOWN_ARROW,
        "left": MSO_SHAPE.LEFT_ARROW,
    }
    arrow = slide.shapes.add_shape(
        shape_map.get(direction, MSO_SHAPE.RIGHT_ARROW),
        Inches(left_in),
        Inches(top_in),
        Inches(width_in),
        Inches(height_in),
    )
    _style_card(arrow, color_rgb)
    return arrow


# =============================================================================
# 1. Process / Workflow Diagram (3 to 6 numbered steps with arrows)
# =============================================================================
def draw_workflow_diagram(
    slide,
    steps: list[WorkflowStep],
    theme: SlideTheme,
    top_in: float = 1.76,
    height_in: float = 4.86,
) -> None:
    if not steps:
        return
    steps = steps[:5]
    n = len(steps)

    margin_x = 0.65
    total_w = 13.333 - 2 * margin_x
    arrow_w = 0.28 if n <= 4 else 0.22
    gap_w = 0.14 if n <= 4 else 0.08
    card_w = (total_w - (n - 1) * (arrow_w + 2 * gap_w)) / n

    for idx, step in enumerate(steps):
        x = margin_x + idx * (card_w + arrow_w + 2 * gap_w)
        step_color = theme.palette[idx % len(theme.palette)]

        # Outer card (crisp 0.035 corner radius)
        card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(top_in + 0.36), Inches(card_w), Inches(height_in - 0.36)
        )
        _style_card(card, theme.surface, theme.border, 1.25, corner_radius=0.035)

        # Colored top accent strip inside card
        strip = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(x + 0.06), Inches(top_in + 0.38), Inches(card_w - 0.12), Inches(0.09)
        )
        _style_card(strip, step_color)

        # Floating circular step badge
        badge_d = 0.70
        badge = slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            Inches(x + (card_w - badge_d) / 2),
            Inches(top_in),
            Inches(badge_d),
            Inches(badge_d),
        )
        _style_card(badge, step_color, theme.surface, 2.5)
        badge.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_pptx_text(
            badge.text_frame,
            f"{step.step_number or idx + 1}",
            is_heading=True,
            size_pt=17,
            color_rgb=(255, 255, 255),
            alignment=PP_ALIGN.CENTER,
            line_spacing=1.0,
        )

        # Step title (Muol Light)
        title_box = slide.shapes.add_textbox(
            Inches(x + 0.12), Inches(top_in + 0.80), Inches(card_w - 0.24), Inches(0.88)
        )
        title_box.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_pptx_text(
            title_box.text_frame,
            truncate_khmer_clean(step.title, 44),
            is_heading=True,
            size_pt=14.5 if n <= 4 else 12.5,
            color_rgb=step_color if not theme.is_dark else theme.text_dark,
            alignment=PP_ALIGN.CENTER,
            line_spacing=1.22,
            auto_fit_box_in=(card_w - 0.24, 0.84),
            min_size_pt=10.5,
        )

        # Divider line
        div = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            Inches(x + card_w * 0.2),
            Inches(top_in + 1.76),
            Inches(card_w * 0.6),
            Inches(0.025),
        )
        _style_card(div, theme.border)

        # Step description (Siemreap — strictly bounded inside card!)
        desc_h = height_in - 1.98
        desc_box = slide.shapes.add_textbox(
            Inches(x + 0.14), Inches(top_in + 1.88), Inches(card_w - 0.28), Inches(desc_h)
        )
        set_pptx_text(
            desc_box.text_frame,
            truncate_khmer_clean(step.description, 210 if n <= 4 else 155),
            is_heading=False,
            size_pt=13.5 if n <= 4 else 11.5,
            color_rgb=theme.text_muted if not theme.is_dark else theme.text_dark,
            alignment=PP_ALIGN.CENTER,
            line_spacing=1.30,
            auto_fit_box_in=(card_w - 0.28, desc_h),
            min_size_pt=9.5,
        )

        # Connector arrow to next card
        if idx < n - 1:
            ax = x + card_w + gap_w
            ay = top_in + height_in * 0.48
            _add_arrow(slide, ax, ay, arrow_w, 0.26, theme.secondary, "right")


# =============================================================================
# 2. Semantic Flowchart Diagram (Start / Process / Decision Diamond / End)
# =============================================================================
def draw_flowchart_diagram(
    slide,
    nodes: list[FlowchartNode],
    theme: SlideTheme,
    top_in: float = 1.85,
    height_in: float = 4.85,
) -> None:
    if not nodes:
        return
    nodes = nodes[:8]
    n = len(nodes)

    # 1-row layout for <= 4 nodes, 2-row snake layout for 5..8 nodes
    rows = 1 if n <= 4 else 2
    per_row = math.ceil(n / rows)

    margin_x = 0.65
    usable_w = 13.333 - 2 * margin_x
    arrow_w = 0.36
    gap_x = 0.14
    node_w = (usable_w - (per_row - 1) * (arrow_w + 2 * gap_x)) / per_row
    node_h = 1.75 if rows == 1 else 1.55
    row_gap = 1.10

    for idx, node in enumerate(nodes):
        row = idx // per_row
        col = idx % per_row
        # Snake direction on row 1 (right-to-left) for natural visual flow
        vis_col = col if row == 0 else (per_row - 1 - col)
        x = margin_x + vis_col * (node_w + arrow_w + 2 * gap_x)
        y = top_in + (0.85 if rows == 1 else 0.25) + row * (node_h + row_gap)

        # Pick semantic shape & color
        if node.node_type == "start":
            mso = MSO_SHAPE.FLOWCHART_TERMINATOR
            fill = theme.accent
            txt_col = (255, 255, 255)
        elif node.node_type == "end":
            mso = MSO_SHAPE.FLOWCHART_TERMINATOR
            fill = theme.primary
            txt_col = theme.text_on_primary
        elif node.node_type == "decision":
            mso = MSO_SHAPE.DIAMOND
            fill = theme.secondary
            txt_col = (255, 255, 255)
        else:
            mso = MSO_SHAPE.ROUNDED_RECTANGLE
            fill = theme.surface
            txt_col = theme.text_dark

        border = theme.primary if node.node_type == "process" else None
        shape = slide.shapes.add_shape(mso, Inches(x), Inches(y), Inches(node_w), Inches(node_h))
        _style_card(shape, fill, border, 1.75 if border else 0, corner_radius=0.06)
        shape.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE

        pad_w = node_w * (0.62 if node.node_type == "decision" else 0.86)
        pad_h = node_h * (0.62 if node.node_type == "decision" else 0.82)
        max_lbl = 38 if node.node_type == "decision" else 68
        set_pptx_text(
            shape.text_frame,
            truncate_khmer_clean(node.label, max_lbl),
            is_heading=(node.node_type in ("start", "end")),
            size_pt=14.0 if n <= 5 else 12.0,
            bold=(node.node_type == "decision"),
            color_rgb=txt_col,
            alignment=PP_ALIGN.CENTER,
            line_spacing=1.22,
            auto_fit_box_in=(pad_w, pad_h),
            min_size_pt=9.5,
        )

        # Draw connector to next sequential node
        if idx < n - 1:
            next_row = (idx + 1) // per_row
            edge_label = node.edge_labels[0] if node.edge_labels else ""
            if next_row == row:
                if row == 0:
                    ax = x + node_w + gap_x
                    _add_arrow(slide, ax, y + node_h / 2 - 0.14, arrow_w, 0.28, theme.secondary, "right")
                else:
                    ax = x - gap_x - arrow_w
                    _add_arrow(slide, ax, y + node_h / 2 - 0.14, arrow_w, 0.28, theme.secondary, "left")
                if edge_label:
                    lbl = slide.shapes.add_textbox(Inches(ax - 0.15), Inches(y + node_h / 2 - 0.48), Inches(arrow_w + 0.3), Inches(0.30))
                    set_pptx_text(lbl.text_frame, edge_label, size_pt=9, color_rgb=theme.text_muted, alignment=PP_ALIGN.CENTER)
            else:
                # Vertical turn-down arrow from end of row 0 to start of row 1
                ax = x + node_w / 2 - 0.15
                ay = y + node_h + 0.18
                _add_arrow(slide, ax, ay, 0.30, row_gap - 0.36, theme.secondary, "down")
                if edge_label:
                    lbl = slide.shapes.add_textbox(Inches(ax + 0.34), Inches(ay + 0.15), Inches(1.2), Inches(0.32))
                    set_pptx_text(lbl.text_frame, edge_label, size_pt=9.5, color_rgb=theme.text_muted)


# =============================================================================
# 3. Circular Cycle Diagram (4 to 6 nodes around a core hub)
# =============================================================================
def draw_cycle_diagram(
    slide,
    center_title: str,
    steps: list[WorkflowStep],
    theme: SlideTheme,
    top_in: float = 1.75,
) -> None:
    if not steps:
        return
    steps = steps[:6]
    n = len(steps)

    cx, cy = 6.666, top_in + 2.55
    rx, ry = 4.25, 1.95

    # Connecting ring behind nodes
    ring = slide.shapes.add_shape(
        MSO_SHAPE.DONUT, Inches(cx - rx + 0.4), Inches(cy - ry + 0.15), Inches((rx - 0.4) * 2), Inches((ry - 0.15) * 2)
    )
    _style_card(ring, theme.border)
    ring.adjustments[0] = 0.04

    # Center hub circle
    hub_d = 2.15
    hub = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(cx - hub_d / 2), Inches(cy - hub_d / 2), Inches(hub_d), Inches(hub_d)
    )
    _style_card(hub, theme.primary, theme.secondary, 3.0)
    hub.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    set_pptx_text(
        hub.text_frame,
        center_title,
        is_heading=True,
        size_pt=13,
        color_rgb=theme.text_on_primary,
        alignment=PP_ALIGN.CENTER,
        line_spacing=1.28,
        auto_fit_box_in=(hub_d - 0.35, hub_d - 0.35),
        min_size_pt=9.5,
    )

    card_w, card_h = 2.95, 1.32
    for idx, step in enumerate(steps):
        angle = -math.pi / 2 + (2 * math.pi * idx / n)
        nx = cx + rx * math.cos(angle) - card_w / 2
        ny = cy + ry * math.sin(angle) - card_h / 2
        col = theme.palette[idx % len(theme.palette)]

        box = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(nx), Inches(ny), Inches(card_w), Inches(card_h)
        )
        _style_card(box, theme.surface, col, 2.0, corner_radius=0.06)

        # Mini badge
        b = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(nx - 0.16), Inches(ny - 0.16), Inches(0.42), Inches(0.42))
        _style_card(b, col)
        b.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_pptx_text(b.text_frame, str(idx + 1), is_heading=True, size_pt=11, color_rgb=(255, 255, 255), alignment=PP_ALIGN.CENTER, line_spacing=1.0)

        # Title + desc inside node
        tb = slide.shapes.add_textbox(Inches(nx + 0.18), Inches(ny + 0.08), Inches(card_w - 0.28), Inches(card_h - 0.14))
        t_clean = truncate_khmer_clean(step.title, 34)
        d_clean = truncate_khmer_clean(step.description, 115) if step.description else ""
        text = f"{t_clean}\n{d_clean}" if d_clean else t_clean
        set_pptx_text(
            tb.text_frame,
            text,
            is_heading=False,
            size_pt=10.5,
            color_rgb=theme.text_dark,
            alignment=PP_ALIGN.LEFT,
            line_spacing=1.24,
            auto_fit_box_in=(card_w - 0.28, card_h - 0.16),
            min_size_pt=8.5,
        )


# =============================================================================
# 4. Hierarchy / Concept Tree Diagram
# =============================================================================
def draw_hierarchy_diagram(
    slide,
    root_title: str,
    children: list[WorkflowStep],
    theme: SlideTheme,
    top_in: float = 1.72,
) -> None:
    if not children:
        return
    children = children[:4]
    n = len(children)

    # Root box
    root_w, root_h = 5.2, 0.84
    rx = (13.333 - root_w) / 2
    root = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(rx), Inches(top_in), Inches(root_w), Inches(root_h))
    _style_card(root, theme.primary, corner_radius=0.08)
    root.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    set_pptx_text(
        root.text_frame,
        truncate_khmer_clean(root_title, 48),
        is_heading=True,
        size_pt=14.5,
        color_rgb=theme.text_on_primary,
        alignment=PP_ALIGN.CENTER,
        auto_fit_box_in=(root_w - 0.24, root_h - 0.14),
        min_size_pt=10.5,
    )

    # Vertical stem down from root
    stem_y = top_in + root_h
    stem = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6.65), Inches(stem_y), Inches(0.04), Inches(0.36))
    _style_card(stem, theme.secondary)

    margin_x = 0.65
    gap = 0.26
    total_w = 13.333 - 2 * margin_x
    card_w = (total_w - (n - 1) * gap) / n
    child_y = stem_y + 0.72
    card_h = 3.36  # Ends at 1.72 + 0.84 + 0.72 + 3.36 = 6.64" (safely above 7.00" footer!)

    # Horizontal bar spanning child centers
    first_cx = margin_x + card_w / 2
    last_cx = margin_x + (n - 1) * (card_w + gap) + card_w / 2
    hbar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(first_cx), Inches(stem_y + 0.34), Inches(max(last_cx - first_cx, 0.1)), Inches(0.04)
    )
    _style_card(hbar, theme.secondary)

    for idx, child in enumerate(children):
        x = margin_x + idx * (card_w + gap)
        cx = x + card_w / 2
        col = theme.palette[idx % len(theme.palette)]

        # Vertical drop connector
        drop = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(cx - 0.02), Inches(stem_y + 0.36), Inches(0.04), Inches(0.36))
        _style_card(drop, col)

        # Child header band
        hdr = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(child_y), Inches(card_w), Inches(0.72))
        _style_card(hdr, col, corner_radius=0.08)
        hdr.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_pptx_text(
            hdr.text_frame,
            truncate_khmer_clean(child.title, 40),
            is_heading=True,
            size_pt=12.5 if n <= 3 else 11.5,
            color_rgb=(255, 255, 255),
            alignment=PP_ALIGN.CENTER,
            auto_fit_box_in=(card_w - 0.20, 0.64),
            min_size_pt=9.5,
        )

        # Child body card
        body = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(child_y + 0.78), Inches(card_w), Inches(card_h - 0.78))
        _style_card(body, theme.surface, theme.border, 1.2, corner_radius=0.04)
        tb = slide.shapes.add_textbox(Inches(x + 0.14), Inches(child_y + 0.90), Inches(card_w - 0.28), Inches(card_h - 1.00))
        set_pptx_text(
            tb.text_frame,
            truncate_khmer_clean(child.description, 210),
            is_heading=False,
            size_pt=12.5 if n <= 3 else 11.0,
            color_rgb=theme.text_dark,
            alignment=PP_ALIGN.LEFT,
            line_spacing=1.30,
            auto_fit_box_in=(card_w - 0.28, card_h - 1.00),
            min_size_pt=9.0,
        )


# =============================================================================
# 5. Horizontal Timeline Diagram
# =============================================================================
def draw_timeline_diagram(
    slide,
    steps: list[WorkflowStep],
    theme: SlideTheme,
    top_in: float = 1.95,
) -> None:
    if not steps:
        return
    steps = steps[:6]
    n = len(steps)

    margin_x = 0.75
    line_y = top_in + 2.35
    total_w = 13.333 - 2 * margin_x

    # Main horizontal spine
    spine = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(margin_x), Inches(line_y), Inches(total_w), Inches(0.08))
    _style_card(spine, theme.primary)

    slot_w = total_w / n
    for idx, step in enumerate(steps):
        cx = margin_x + slot_w * idx + slot_w / 2
        col = theme.palette[idx % len(theme.palette)]
        is_top = idx % 2 == 0

        # Milestone circle on spine
        dot_d = 0.44
        dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - dot_d / 2), Inches(line_y - dot_d / 2 + 0.04), Inches(dot_d), Inches(dot_d))
        _style_card(dot, col, theme.surface, 2.5)
        dot.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_pptx_text(dot.text_frame, str(idx + 1), is_heading=True, size_pt=11, color_rgb=(255, 255, 255), alignment=PP_ALIGN.CENTER, line_spacing=1.0)

        card_w = min(slot_w * 1.25, 3.0)
        card_h = 1.85
        card_x = max(0.4, min(13.333 - 0.4 - card_w, cx - card_w / 2))
        card_y = (line_y - card_h - 0.35) if is_top else (line_y + 0.42)

        # Stem
        stem_y = (card_y + card_h) if is_top else (line_y + 0.22)
        stem = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(cx - 0.02), Inches(stem_y), Inches(0.04), Inches(0.22))
        _style_card(stem, col)

        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(card_x), Inches(card_y), Inches(card_w), Inches(card_h))
        _style_card(card, theme.surface, col, 1.5, corner_radius=0.05)

        t_box = slide.shapes.add_textbox(Inches(card_x + 0.12), Inches(card_y + 0.08), Inches(card_w - 0.24), Inches(0.50))
        set_pptx_text(
            t_box.text_frame,
            truncate_khmer_clean(step.title, 36),
            is_heading=True,
            size_pt=11.5,
            color_rgb=col if not theme.is_dark else theme.text_dark,
            alignment=PP_ALIGN.CENTER,
            auto_fit_box_in=(card_w - 0.24, 0.48),
            min_size_pt=9.0,
        )

        d_box = slide.shapes.add_textbox(Inches(card_x + 0.12), Inches(card_y + 0.62), Inches(card_w - 0.24), Inches(card_h - 0.72))
        set_pptx_text(
            d_box.text_frame,
            truncate_khmer_clean(step.description, 95),
            is_heading=False,
            size_pt=10.5,
            color_rgb=theme.text_muted if not theme.is_dark else theme.text_dark,
            alignment=PP_ALIGN.CENTER,
            line_spacing=1.24,
            auto_fit_box_in=(card_w - 0.24, card_h - 0.72),
            min_size_pt=8.5,
        )


# =============================================================================
# 6. Comparison Cards (2 or 3 columns)
# =============================================================================
def draw_comparison_cards(
    slide,
    columns: list[ComparisonColumn],
    theme: SlideTheme,
    top_in: float = 1.68,
    height_in: float = 4.96,
) -> None:
    if not columns:
        return
    columns = columns[:3]
    n = len(columns)
    margin_x = 0.65
    gap = 0.34
    card_w = (13.333 - 2 * margin_x - (n - 1) * gap) / n

    for idx, col_data in enumerate(columns):
        x = margin_x + idx * (card_w + gap)
        hdr_color = theme.palette[idx % len(theme.palette)]

        # Card body (crisp executive corners — NEVER giant bowls!)
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(top_in), Inches(card_w), Inches(height_in))
        _style_card(card, theme.surface, theme.border, 1.25, corner_radius=0.035)

        # Header banner
        hdr = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(top_in), Inches(card_w), Inches(0.76))
        _style_card(hdr, hdr_color, corner_radius=0.08)
        hdr.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_pptx_text(
            hdr.text_frame,
            truncate_khmer_clean(col_data.title, 48),
            is_heading=True,
            size_pt=14.5 if n == 2 else 12.5,
            color_rgb=(255, 255, 255),
            alignment=PP_ALIGN.CENTER,
            auto_fit_box_in=(card_w - 0.30, 0.68),
            min_size_pt=10.5,
        )

        # Concise bounded bullet points (max 4 bullets, each cleanly trimmed <= 145 chars)
        clean_pts = [truncate_khmer_clean(pt, 240 if n == 2 else 175) for pt in col_data.points[:4] if pt and pt.strip()]
        pts_text = "\n".join(f"•  {pt}" for pt in clean_pts)
        body_h = height_in - 1.06
        body = slide.shapes.add_textbox(Inches(x + 0.24), Inches(top_in + 0.90), Inches(card_w - 0.48), Inches(body_h))
        set_pptx_text(
            body.text_frame,
            pts_text,
            is_heading=False,
            size_pt=14.0 if n == 2 else 12.5,
            color_rgb=theme.text_dark,
            line_spacing=1.32,
            space_after_pt=6,
            auto_fit_box_in=(card_w - 0.48, body_h),
            min_size_pt=9.5,
        )


# =============================================================================
# 7. Native Styled Table (Khmer Complex Script Safe)
# =============================================================================
def draw_styled_table(
    slide,
    table_data: TableData,
    theme: SlideTheme,
    left_in: float = 0.65,
    top_in: float = 1.90,
    width_in: float = 12.03,
    height_in: float = 4.65,
) -> None:
    if not table_data.headers and not table_data.rows:
        return

    cols = max(len(table_data.headers), max((len(r) for r in table_data.rows), default=1))
    rows_count = (1 if table_data.headers else 0) + len(table_data.rows)
    rows_count = min(rows_count, 9)

    tbl_shape = slide.shapes.add_table(rows_count, cols, Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in))
    table = tbl_shape.table

    # Smart executive column proportions for 3-column summary tables (ល.រ | ប្រធានបទ | ខ្លឹមសារ)
    if cols == 3 and table_data.headers and len(table_data.headers[0]) <= 6:
        table.columns[0].width = Inches(0.85)
        table.columns[1].width = Inches(3.05)
        table.columns[2].width = Inches(width_in - 3.90)

    row_h_in = height_in / max(rows_count, 1)
    row_idx = 0
    if table_data.headers:
        for c in range(cols):
            cell = table.cell(0, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(*theme.primary)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            val = table_data.headers[c] if c < len(table_data.headers) else ""
            col_w_in = table.columns[c].width / 914400.0
            set_pptx_text(
                cell.text_frame,
                val,
                is_heading=True,
                size_pt=14.0,
                color_rgb=theme.text_on_primary,
                alignment=PP_ALIGN.CENTER,
                line_spacing=1.20,
                auto_fit_box_in=(max(col_w_in - 0.16, 0.5), max(row_h_in - 0.10, 0.4)),
                min_size_pt=10.0,
            )
        row_idx = 1

    alt_fill = (241, 245, 249) if not theme.is_dark else (30, 41, 59)
    for r_data in table_data.rows[: rows_count - row_idx]:
        bg = theme.surface if (row_idx % 2 == 1) else alt_fill
        for c in range(cols):
            cell = table.cell(row_idx, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(*bg)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            val = r_data[c] if c < len(r_data) else ""
            col_w_in = table.columns[c].width / 914400.0
            set_pptx_text(
                cell.text_frame,
                truncate_khmer_clean(val, 240),
                is_heading=False,
                size_pt=13.0,
                color_rgb=theme.text_dark,
                alignment=PP_ALIGN.CENTER if (c == 0 and len(val) <= 6) else PP_ALIGN.LEFT,
                line_spacing=1.28,
                auto_fit_box_in=(max(col_w_in - 0.16, 0.5), max(row_h_in - 0.10, 0.45)),
                min_size_pt=9.5,
            )
        row_idx += 1


# =============================================================================
# 8. Native Editable PowerPoint Chart (Bar, Column, Line, Pie)
# =============================================================================
def draw_native_chart(
    slide,
    chart_spec: ChartData,
    theme: SlideTheme,
    left_in: float = 0.75,
    top_in: float = 1.90,
    width_in: float = 11.83,
    height_in: float = 4.75,
) -> None:
    if not chart_spec.categories or not chart_spec.values:
        return

    chart_data = CategoryChartData()
    from ..core.khmer_integrity import prepare_khmer_for_office

    clean_cats = [prepare_khmer_for_office(c, segment_words=False) for c in chart_spec.categories]
    chart_data.categories = clean_cats
    vals = chart_spec.values[: len(clean_cats)]
    if len(vals) < len(clean_cats):
        vals.extend([0.0] * (len(clean_cats) - len(vals)))
    chart_data.add_series(prepare_khmer_for_office(chart_spec.series_name, segment_words=False), vals)

    type_map = {
        "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "bar": XL_CHART_TYPE.BAR_CLUSTERED,
        "line": XL_CHART_TYPE.LINE_MARKERS,
        "pie": XL_CHART_TYPE.PIE,
    }
    xl_type = type_map.get(chart_spec.chart_type, XL_CHART_TYPE.COLUMN_CLUSTERED)

    chart_shape = slide.shapes.add_chart(
        xl_type, Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in), chart_data
    )
    chart = chart_shape.chart
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.legend.font.name = FONT_KHMER_BODY
    chart.legend.font.size = Pt(11)

    if chart_spec.title:
        chart.has_title = True
        chart.chart_title.text_frame.clear()
        p = chart.chart_title.text_frame.paragraphs[0]
        r = p.add_run()
        r.text = prepare_khmer_for_office(chart_spec.title, segment_words=False)
        set_pptx_khmer_font(r, font_name=FONT_KHMER_HEADING, size_pt=13, color_rgb=theme.primary)

    # Apply theme colors to series
    try:
        series = chart.series[0]
        if chart_spec.chart_type == "pie":
            for i, pt in enumerate(series.points):
                pt.format.fill.solid()
                pt.format.fill.fore_color.rgb = RGBColor(*theme.palette[i % len(theme.palette)])
        else:
            series.format.fill.solid()
            series.format.fill.fore_color.rgb = RGBColor(*theme.primary)
    except Exception:
        pass


# =============================================================================
# 9. Layered Offset-Shadow Executive Callout Cards (Inspired by User Slide 11!)
# =============================================================================
def draw_layered_callout_cards(
    slide,
    bullets: list[str],
    theme: SlideTheme,
    top_in: float = 1.68,
    height_in: float = 4.96,
) -> None:
    """
    Draws crisp stacked white bordered cards backed by offset colored shadow layers
    (authentic Cambodian institutional report aesthetic, ultra-readable for Khmer prose).
    """
    items = [truncate_khmer_clean(b, 280) for b in bullets if b and b.strip()][:4]
    if not items:
        return

    n = len(items)
    gap = 0.22
    card_h = (height_in - (n - 1) * gap) / n
    khmer_letters = ["ក.", "ខ.", "គ.", "ឃ."]

    for idx, text in enumerate(items):
        y = top_in + idx * (card_h + gap)
        accent_c = theme.palette[idx % len(theme.palette)]

        # Back offset colored layer
        shadow = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            Inches(0.72),
            Inches(y - 0.05),
            Inches(11.98),
            Inches(card_h),
        )
        _style_card(shadow, accent_c)

        # Foreground crisp card
        fg = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            Inches(0.62),
            Inches(y + 0.02),
            Inches(11.98),
            Inches(card_h),
        )
        _style_card(fg, theme.surface, accent_c, 1.5)

        # Left Khmer letter badge pill
        badge = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(0.82),
            Inches(y + (card_h - 0.54) / 2 + 0.02),
            Inches(0.60),
            Inches(0.54),
        )
        _style_card(badge, accent_c, corner_radius=0.14)
        badge.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_pptx_text(
            badge.text_frame,
            khmer_letters[idx % len(khmer_letters)],
            is_heading=True,
            size_pt=15.5,
            color_rgb=(255, 255, 255),
            alignment=PP_ALIGN.CENTER,
            line_spacing=1.0,
        )

        # Body text box
        tb = slide.shapes.add_textbox(
            Inches(1.60),
            Inches(y + 0.07),
            Inches(10.82),
            Inches(card_h - 0.14),
        )
        tb.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_pptx_text(
            tb.text_frame,
            text,
            is_heading=False,
            size_pt=16.5 if n <= 3 else 14.5,
            color_rgb=theme.text_dark,
            line_spacing=1.30,
            auto_fit_box_in=(10.82, card_h - 0.16),
            min_size_pt=10.5,
        )


# =============================================================================
# 10. Dashed-Border KPI Summary Cards with Khmer Letter Badges (User Slide 20!)
# =============================================================================
def draw_kpi_khmer_cards(
    slide,
    bullets: list[str],
    theme: SlideTheme,
    top_in: float = 1.80,
    height_in: float = 4.05,
) -> None:
    """
    Draws 3 to 4 crisp rounded dashed-border KPI summary cards across the slide,
    each anchored by a bottom colored circle Khmer letter badge (`ក ខ គ ឃ ង`).
    """
    from pptx.enum.dml import MSO_LINE_DASH_STYLE

    items = [truncate_khmer_clean(b, 165) for b in bullets if b and b.strip()][:4]
    if not items:
        return
    n = len(items)
    khmer_badges = ["ក", "ខ", "គ", "ឃ", "ង"]

    margin_x = 0.62
    gap_x = 0.24
    total_w = 13.333 - 2 * margin_x
    cw = (total_w - (n - 1) * gap_x) / n

    for idx, text in enumerate(items):
        x = margin_x + idx * (cw + gap_x)
        col = theme.palette[idx % len(theme.palette)]

        card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(x),
            Inches(top_in),
            Inches(cw),
            Inches(height_in),
        )
        _style_card(card, theme.surface, col, 2.0, corner_radius=0.05)
        try:
            card.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        except Exception:
            pass

        # Text inside card (upper 78%)
        tb = slide.shapes.add_textbox(
            Inches(x + 0.14),
            Inches(top_in + 0.20),
            Inches(cw - 0.28),
            Inches(height_in - 1.05),
        )
        tb.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_pptx_text(
            tb.text_frame,
            text,
            is_heading=False,
            size_pt=15.0 if n <= 4 else 13.5,
            color_rgb=theme.text_dark,
            alignment=PP_ALIGN.CENTER,
            line_spacing=1.32,
            auto_fit_box_in=(cw - 0.28, height_in - 1.05),
            min_size_pt=10.5,
        )

        # Bottom circular Khmer letter badge (`ក ខ គ ឃ ង`)
        bd = 0.68
        badge = slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            Inches(x + (cw - bd) / 2),
            Inches(top_in + height_in - bd * 0.65),
            Inches(bd),
            Inches(bd),
        )
        _style_card(badge, col, theme.surface, 2.5)
        badge.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_pptx_text(
            badge.text_frame,
            khmer_badges[idx % len(khmer_badges)],
            is_heading=True,
            size_pt=17,
            color_rgb=(255, 255, 255),
            alignment=PP_ALIGN.CENTER,
            line_spacing=1.0,
        )


# =============================================================================
# 11. Milestone Journey Roadmap with Numbered Pin Badges (User Slides 6-7!)
# =============================================================================
def draw_milestone_roadmap(
    slide,
    steps: list[WorkflowStep],
    theme: SlideTheme,
    top_in: float = 1.72,
    height_in: float = 4.94,
) -> None:
    """
    Draws a sleek modern milestone journey ribbon with dashed connector rail,
    numbered milestone circles, and alternating top/bottom callout cards strictly
    bounded between top=1.72" and bottom=6.66" (ZERO footer overlap!).
    """
    from pptx.enum.dml import MSO_LINE_DASH_STYLE

    if not steps:
        return
    steps = steps[:4]
    n = len(steps)

    margin_x = 0.68
    usable_w = 13.333 - 2 * margin_x
    rail_y = top_in + height_in * 0.50  # 4.19"

    # Dashed central journey track
    rail = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(margin_x + 0.3),
        Inches(rail_y - 0.04),
        Inches(usable_w - 0.6),
        Inches(0.08),
    )
    _style_card(rail, theme.primary)
    try:
        rail.line.color.rgb = RGBColor(*theme.secondary)
        rail.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    except Exception:
        pass

    slot_w = usable_w / n
    khmer_nums = ["១", "២", "៣", "៤", "៥"]

    for idx, step in enumerate(steps):
        cx = margin_x + slot_w * idx + slot_w / 2
        col = theme.palette[idx % len(theme.palette)]
        is_top = idx % 2 == 0

        # Circular milestone node on track
        nd = 0.66
        node = slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            Inches(cx - nd / 2),
            Inches(rail_y - nd / 2),
            Inches(nd),
            Inches(nd),
        )
        _style_card(node, col, theme.surface, 2.5)
        node.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_pptx_text(
            node.text_frame,
            khmer_nums[idx % len(khmer_nums)],
            is_heading=True,
            size_pt=17.5,
            color_rgb=(255, 255, 255),
            alignment=PP_ALIGN.CENTER,
            line_spacing=1.0,
        )

        # Vertical stem linking rail to milestone card (strictly <= 6.66" bottom!)
        card_w = min(2.90, slot_w * 0.96)
        card_h = 1.92
        card_x = max(0.45, min(13.333 - card_w - 0.45, cx - card_w / 2))
        if is_top:
            card_y = top_in + 0.02
            stem_y = card_y + card_h
            stem_h = max(0.14, (rail_y - nd / 2) - stem_y)
        else:
            card_y = rail_y + nd / 2 + 0.22
            stem_y = rail_y + nd / 2
            stem_h = 0.22

        stem = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(cx - 0.025), Inches(stem_y), Inches(0.05), Inches(stem_h))
        _style_card(stem, col)

        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(card_x), Inches(card_y), Inches(card_w), Inches(card_h))
        _style_card(card, theme.surface, col, 1.5, corner_radius=0.05)

        t_box = slide.shapes.add_textbox(Inches(card_x + 0.12), Inches(card_y + 0.08), Inches(card_w - 0.24), Inches(0.42))
        set_pptx_text(
            t_box.text_frame,
            truncate_khmer_clean(step.title, 36),
            is_heading=True,
            size_pt=12.5,
            color_rgb=col if not theme.is_dark else theme.text_dark,
            alignment=PP_ALIGN.CENTER,
            line_spacing=1.15,
            auto_fit_box_in=(card_w - 0.24, 0.40),
            min_size_pt=10.0,
        )

        d_box = slide.shapes.add_textbox(
            Inches(card_x + 0.12),
            Inches(card_y + 0.52),
            Inches(card_w - 0.24),
            Inches(card_h - 0.60),
        )
        set_pptx_text(
            d_box.text_frame,
            truncate_khmer_clean(step.description, 160),
            is_heading=False,
            size_pt=11.5,
            color_rgb=theme.text_dark,
            alignment=PP_ALIGN.CENTER,
            line_spacing=1.24,
            auto_fit_box_in=(card_w - 0.24, card_h - 0.60),
            min_size_pt=9.0,
        )


# =============================================================================
# 9. PYRAMID TIERS DIAGRAM (Strategic / Legal / Academic Hierarchy)
# =============================================================================
def draw_pyramid_diagram(
    slide,
    steps,
    theme,
    top_in: float = 1.76,
    height_in: float = 4.86,
) -> None:
    """Centered stepped pyramid tiers with side Khmer callout cards (no overlap)."""
    items = list(steps or [])[:5]
    if not items:
        return
    n = len(items)
    pyr_cx = 3.55
    max_w = 5.40
    min_w = 1.95
    gap_y = 0.08
    tier_h = (height_in - gap_y * (n - 1)) / n
    kh_nums = ["១", "២", "៣", "៤", "៥"]

    for idx, step in enumerate(items):
        col = theme.palette[idx % len(theme.palette)]
        frac = (idx + 1) / max(1, n)
        tw = min_w + (max_w - min_w) * frac
        ty = top_in + idx * (tier_h + gap_y)
        tx = pyr_cx - tw / 2

        shp = slide.shapes.add_shape(MSO_SHAPE.TRAPEZOID if hasattr(MSO_SHAPE, "TRAPEZOID") else MSO_SHAPE.ROUNDED_RECTANGLE, Inches(tx), Inches(ty), Inches(tw), Inches(tier_h))
        _style_card(shp, col, theme.surface, 1.5, corner_radius=0.04)
        shp.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_pptx_text(
            shp.text_frame,
            f"{kh_nums[idx % 5]}. {truncate_khmer_clean(step.title, 26)}",
            is_heading=True,
            size_pt=12.5,
            color_rgb=(255, 255, 255),
            alignment=PP_ALIGN.CENTER,
            line_spacing=1.12,
            auto_fit_box_in=(max(1.2, tw - 0.35), tier_h - 0.08),
            min_size_pt=9.5,
        )

        # Connector line + right explanation card
        conn_x = tx + tw + 0.04
        card_x = 6.62
        card_w = 6.08
        if card_x - conn_x > 0.08:
            conn = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(conn_x), Inches(ty + tier_h / 2 - 0.02), Inches(card_x - conn_x), Inches(0.04))
            _style_card(conn, col)

        rcard = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(card_x), Inches(ty), Inches(card_w), Inches(tier_h))
        _style_card(rcard, theme.surface, col, 1.4, corner_radius=0.05)
        rbox = slide.shapes.add_textbox(Inches(card_x + 0.14), Inches(ty + 0.06), Inches(card_w - 0.28), Inches(tier_h - 0.12))
        rbox.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_pptx_text(
            rbox.text_frame,
            truncate_khmer_clean(f"{step.title} — {step.description}" if step.description else step.title, 145),
            is_heading=False,
            size_pt=12.5,
            color_rgb=theme.text_dark,
            alignment=PP_ALIGN.LEFT,
            line_spacing=1.22,
            auto_fit_box_in=(card_w - 0.28, tier_h - 0.12),
            min_size_pt=9.5,
        )


# =============================================================================
# 10. 2x2 EXECUTIVE MATRIX DIAGRAM (SWOT / Risk-Impact / Priority Grid)
# =============================================================================
def draw_matrix_2x2_diagram(
    slide,
    steps,
    theme,
    top_in: float = 1.76,
    height_in: float = 4.86,
) -> None:
    """Clean 4-quadrant 2x2 analytical matrix with bold color headers & generous text room."""
    items = list(steps or [])[:4]
    if not items:
        return
    margin_x = 0.65
    gap_x = 0.28
    gap_y = 0.22
    cell_w = (13.333 - 2 * margin_x - gap_x) / 2
    cell_h = (height_in - gap_y) / 2
    kh_nums = ["១", "២", "៣", "៤"]

    for idx, step in enumerate(items):
        r = idx // 2
        c = idx % 2
        x = margin_x + c * (cell_w + gap_x)
        y = top_in + r * (cell_h + gap_y)
        col = theme.palette[idx % len(theme.palette)]

        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(cell_w), Inches(cell_h))
        _style_card(card, theme.surface, col, 1.8, corner_radius=0.05)

        hdr = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(cell_w), Inches(0.52))
        _style_card(hdr, col, corner_radius=0.05)
        hdr.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_pptx_text(
            hdr.text_frame,
            f"{kh_nums[idx % 4]}. {truncate_khmer_clean(step.title, 38)}",
            is_heading=True,
            size_pt=13.5,
            color_rgb=(255, 255, 255),
            alignment=PP_ALIGN.CENTER,
            line_spacing=1.15,
            auto_fit_box_in=(cell_w - 0.24, 0.46),
            min_size_pt=10.5,
        )

        body = slide.shapes.add_textbox(Inches(x + 0.16), Inches(y + 0.58), Inches(cell_w - 0.32), Inches(cell_h - 0.68))
        set_pptx_text(
            body.text_frame,
            truncate_khmer_clean(step.description or step.title, 220),
            is_heading=False,
            size_pt=13.0,
            color_rgb=theme.text_dark,
            alignment=PP_ALIGN.LEFT,
            line_spacing=1.28,
            auto_fit_box_in=(cell_w - 0.32, cell_h - 0.70),
            min_size_pt=10.0,
        )


# =============================================================================
# 11. CHEVRON PROCESS DIAGRAM (Sequential Executive Pipeline)
# =============================================================================
def draw_chevron_process_diagram(
    slide,
    steps,
    theme,
    top_in: float = 1.80,
    height_in: float = 4.78,
) -> None:
    """Horizontal interlocking Chevron stage ribbons above structured detail cards."""
    items = list(steps or [])[:5]
    if not items:
        return
    n = len(items)
    margin_x = 0.62
    gap_x = 0.14
    usable_w = 13.333 - 2 * margin_x
    slot_w = (usable_w - gap_x * (n - 1)) / n
    chev_h = 0.92
    card_y = top_in + chev_h + 0.18
    card_h = height_in - chev_h - 0.18
    kh_nums = ["១", "២", "៣", "៤", "៥"]

    for idx, step in enumerate(items):
        x = margin_x + idx * (slot_w + gap_x)
        col = theme.palette[idx % len(theme.palette)]

        chev = slide.shapes.add_shape(MSO_SHAPE.CHEVRON, Inches(x), Inches(top_in), Inches(slot_w + 0.08), Inches(chev_h))
        _style_card(chev, col, theme.surface, 1.5)
        chev.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_pptx_text(
            chev.text_frame,
            f"ជំហាន {kh_nums[idx % 5]}",
            is_heading=True,
            size_pt=14.0,
            color_rgb=(255, 255, 255),
            alignment=PP_ALIGN.CENTER,
            line_spacing=1.1,
        )

        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(card_y), Inches(slot_w), Inches(card_h))
        _style_card(card, theme.surface, col, 1.5, corner_radius=0.05)

        tbox = slide.shapes.add_textbox(Inches(x + 0.12), Inches(card_y + 0.12), Inches(slot_w - 0.24), Inches(0.68))
        set_pptx_text(
            tbox.text_frame,
            truncate_khmer_clean(step.title, 44),
            is_heading=True,
            size_pt=13.0,
            color_rgb=col if not theme.is_dark else theme.text_dark,
            alignment=PP_ALIGN.CENTER,
            line_spacing=1.18,
            auto_fit_box_in=(slot_w - 0.24, 0.64),
            min_size_pt=10.0,
        )

        dbox = slide.shapes.add_textbox(Inches(x + 0.12), Inches(card_y + 0.86), Inches(slot_w - 0.24), Inches(card_h - 0.98))
        set_pptx_text(
            dbox.text_frame,
            truncate_khmer_clean(step.description, 200),
            is_heading=False,
            size_pt=12.0,
            color_rgb=theme.text_dark,
            alignment=PP_ALIGN.LEFT,
            line_spacing=1.26,
            auto_fit_box_in=(slot_w - 0.24, card_h - 1.00),
            min_size_pt=9.5,
        )


# =============================================================================
# 12. FUNNEL CONVERSION / SCREENING DIAGRAM (Audit & Legal Filtering)
# =============================================================================
def draw_funnel_diagram(
    slide,
    steps,
    theme,
    top_in: float = 1.76,
    height_in: float = 4.86,
) -> None:
    """Top-down tapering funnel bars on the left paired with aligned detail insights."""
    items = list(steps or [])[:5]
    if not items:
        return
    n = len(items)
    fun_cx = 3.45
    max_w = 5.40
    min_w = 2.05
    gap_y = 0.08
    tier_h = (height_in - gap_y * (n - 1)) / n
    kh_nums = ["១", "២", "៣", "៤", "៥"]

    for idx, step in enumerate(items):
        col = theme.palette[idx % len(theme.palette)]
        frac = 1.0 - (idx / max(1, n))
        tw = min_w + (max_w - min_w) * frac
        ty = top_in + idx * (tier_h + gap_y)
        tx = fun_cx - tw / 2

        bar = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(tx), Inches(ty), Inches(tw), Inches(tier_h))
        _style_card(bar, col, theme.surface, 1.5, corner_radius=0.06)
        bar.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_pptx_text(
            bar.text_frame,
            f"{kh_nums[idx % 5]}. {truncate_khmer_clean(step.title, 28)}",
            is_heading=True,
            size_pt=12.5,
            color_rgb=(255, 255, 255),
            alignment=PP_ALIGN.CENTER,
            line_spacing=1.14,
            auto_fit_box_in=(max(1.2, tw - 0.25), tier_h - 0.08),
            min_size_pt=9.5,
        )

        card_x = 6.50
        card_w = 6.20
        conn_x = tx + tw + 0.04
        if card_x - conn_x > 0.08:
            conn = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(conn_x), Inches(ty + tier_h / 2 - 0.02), Inches(card_x - conn_x), Inches(0.04))
            _style_card(conn, col)

        rcard = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(card_x), Inches(ty), Inches(card_w), Inches(tier_h))
        _style_card(rcard, theme.surface, col, 1.4, corner_radius=0.05)
        rbox = slide.shapes.add_textbox(Inches(card_x + 0.14), Inches(ty + 0.06), Inches(card_w - 0.28), Inches(tier_h - 0.12))
        rbox.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_pptx_text(
            rbox.text_frame,
            truncate_khmer_clean(step.description or step.title, 150),
            is_heading=False,
            size_pt=12.5,
            color_rgb=theme.text_dark,
            alignment=PP_ALIGN.LEFT,
            line_spacing=1.22,
            auto_fit_box_in=(card_w - 0.28, tier_h - 0.12),
            min_size_pt=9.5,
        )

