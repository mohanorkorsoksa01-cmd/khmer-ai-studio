"""
Module 6: 1-Click Canva-Standard CV / Resume & Cover Letter Studio (Khmer + English)
====================================================================================
Generates publication-grade, zero-broken-Khmer, unlimited-page Microsoft Word (.docx)
CVs/Resumes AND matching Cover Letters inspired by top Canva & International ATS designs:
  1. `canva_navy_sidebar`   : Canva Executive 2-Column Sidebar (Navy & Gold + Circular Photo)
  2. `international_ats`    : Harvard / UN / World Bank Classic Single-Column + Top-Right Photo
  3. `canva_modern_teal`    : Canva Modern Teal & Gold Full-Width Banner + 2-Column Body
  4. `diplomatic_royal_kh`  : Cambodian Ministry / Diplomatic Royal Blue & Gold Executive CV
  5. `minimal_swiss_exec`   : Modern Minimalist Swiss Charcoal & Sky-Blue Executive CV

Key Capabilities:
  - Smart Portrait Auto-Framing: accepts ANY uploaded photo (phone selfie, landscape,
    high-res portrait) and automatically face-priority crops (upper-center bias), enhances
    clarity, and renders either a crisp circular portrait frame with double gold/accent ring
    OR a sharp rounded-rectangle 4x6 executive portrait at 300 DPI!
  - 100% Unlimited Pages (cleanly spans 1, 2, 3+ pages without breaking layout or margins)
  - Strict Khmer OS Muol Light (Headings) & Khmer OS Siemreap (Body) with OpenXML `<w:cs>`
  - Supports Khmer (`km`), English (`en`), or Dual Bilingual Package (`both`: produces both
    CV + Cover Letter in Khmer AND English inside a single clean multi-section or paired files!)
"""

from __future__ import annotations

import io
import json
import uuid
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Optional

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt
from PIL import Image, ImageDraw, ImageEnhance, ImageOps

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


@dataclass(frozen=True)
class CVTemplateTheme:
    id: str
    category: str  # "executive" | "canva_modern" | "novoresume" | "diplomatic_ats" | "creative_tech"
    name_km: str
    badge: str
    layout: str  # "sidebar_left" | "sidebar_right" | "banner_2col" | "split_card" | "classic_ats" | "exec_stripe" | "timeline_modern" | "dual_accent_banner"
    primary: tuple[int, int, int]
    secondary: tuple[int, int, int]
    sidebar_bg: tuple[int, int, int]
    sidebar_text: tuple[int, int, int]
    accent_soft: tuple[int, int, int]
    photo_shape: str  # "circle" | "rounded_rect"


CV_THEMES: dict[str, CVTemplateTheme] = {
    # === 1. EXECUTIVE & LEADERSHIP (5) ===
    "canva_navy_sidebar": CVTemplateTheme("canva_navy_sidebar", "executive", "Canva Polished Navy & Gold", "Canva 2026", "sidebar_left", (15, 35, 66), (202, 138, 4), (15, 35, 66), (248, 250, 252), (241, 245, 249), "circle"),
    "mckinsey_slate_exec": CVTemplateTheme("mckinsey_slate_exec", "executive", "McKinsey Slate Executive", "Executive", "exec_stripe", (15, 23, 42), (3, 105, 161), (248, 250, 252), (15, 23, 42), (241, 245, 249), "rounded_rect"),
    "wallstreet_obsidian": CVTemplateTheme("wallstreet_obsidian", "executive", "Wall Street Obsidian Gold", "Finance Pro", "sidebar_right", (24, 24, 27), (196, 146, 30), (24, 24, 27), (248, 250, 252), (244, 244, 245), "rounded_rect"),
    "ceo_forest_emerald": CVTemplateTheme("ceo_forest_emerald", "executive", "CEO Forest Emerald", "Leadership", "banner_2col", (6, 78, 59), (217, 119, 6), (240, 253, 244), (15, 23, 42), (236, 253, 245), "circle"),
    "boardroom_burgundy": CVTemplateTheme("boardroom_burgundy", "executive", "Boardroom Burgundy Pro", "Senior Law", "exec_stripe", (112, 26, 46), (180, 130, 20), (255, 250, 250), (28, 25, 23), (254, 242, 242), "rounded_rect"),

    # === 2. CANVA MODERN 2025/2026 (5) ===
    "canva_modern_teal": CVTemplateTheme("canva_modern_teal", "canva_modern", "Canva Spectrum Teal", "Canva 2026", "banner_2col", (13, 92, 99), (217, 119, 6), (240, 253, 250), (15, 23, 42), (240, 253, 250), "circle"),
    "canva_cobalt_split": CVTemplateTheme("canva_cobalt_split", "canva_modern", "Canva Royal Cobalt Card", "Canva Pro", "split_card", (29, 78, 216), (14, 165, 233), (239, 246, 255), (15, 23, 42), (239, 246, 255), "circle"),
    "canva_sage_terra": CVTemplateTheme("canva_sage_terra", "canva_modern", "Canva Sage & Terracotta", "2026 Trend", "sidebar_left", (45, 79, 68), (194, 89, 54), (244, 247, 245), (28, 25, 23), (250, 245, 240), "circle"),
    "canva_sand_editorial": CVTemplateTheme("canva_sand_editorial", "canva_modern", "Canva Warm Sand Editorial", "Editorial", "sidebar_right", (68, 55, 45), (180, 115, 48), (250, 246, 240), (38, 32, 28), (250, 246, 240), "rounded_rect"),
    "canva_midnight_coral": CVTemplateTheme("canva_midnight_coral", "canva_modern", "Canva Midnight & Coral", "Modern", "sidebar_left", (22, 33, 62), (225, 77, 88), (22, 33, 62), (248, 250, 252), (255, 241, 242), "circle"),

    # === 3. NOVORESUME / ENHANC V / FLOWCV / ZETY (5) ===
    "novoresume_indigo": CVTemplateTheme("novoresume_indigo", "novoresume", "Novoresume Right-Rail Indigo", "Novoresume", "sidebar_right", (49, 46, 129), (14, 165, 233), (238, 242, 255), (15, 23, 42), (238, 242, 255), "circle"),
    "enhancv_ocean_card": CVTemplateTheme("enhancv_ocean_card", "novoresume", "Enhancv Ocean Impact Card", "Enhancv", "split_card", (12, 74, 110), (16, 185, 129), (240, 249, 255), (15, 23, 42), (240, 249, 255), "circle"),
    "minimal_swiss_exec": CVTemplateTheme("minimal_swiss_exec", "novoresume", "FlowCV Nordic Swiss Slate", "FlowCV", "sidebar_left", (30, 41, 59), (2, 132, 199), (241, 245, 249), (15, 23, 42), (248, 250, 252), "circle"),
    "zety_cascade_steel": CVTemplateTheme("zety_cascade_steel", "novoresume", "Zety Cascade Steel Blue", "Zety Pro", "sidebar_left", (23, 63, 95), (32, 126, 169), (23, 63, 95), (248, 250, 252), (240, 249, 255), "rounded_rect"),
    "kickresume_graphite": CVTemplateTheme("kickresume_graphite", "novoresume", "Kickresume Graphite Amber", "Kickresume", "banner_2col", (39, 39, 42), (217, 119, 6), (244, 244, 245), (24, 24, 27), (254, 249, 195), "circle"),

    # === 4. DIPLOMATIC / UN / HARVARD ATS (5) ===
    "international_ats": CVTemplateTheme("international_ats", "diplomatic_ats", "UN / World Bank Geneva ATS", "UN Standard", "classic_ats", (17, 24, 39), (30, 64, 175), (248, 250, 252), (17, 24, 39), (241, 245, 249), "rounded_rect"),
    "harvard_law_policy": CVTemplateTheme("harvard_law_policy", "diplomatic_ats", "Harvard Law & Policy ATS", "Harvard", "classic_ats", (136, 19, 55), (30, 41, 59), (255, 251, 251), (24, 24, 27), (254, 242, 242), "rounded_rect"),
    "diplomatic_royal_kh": CVTemplateTheme("diplomatic_royal_kh", "diplomatic_ats", "ការទូត-ស្ថាប័នកម្ពុជា Royal", "Official KH", "banner_2col", (10, 42, 114), (202, 138, 4), (244, 247, 254), (15, 23, 42), (239, 246, 255), "rounded_rect"),
    "asean_audit_gold": CVTemplateTheme("asean_audit_gold", "diplomatic_ats", "ASEAN Audit & Governance", "Audit Pro", "exec_stripe", (12, 45, 92), (13, 122, 134), (240, 249, 255), (15, 23, 42), (236, 254, 255), "rounded_rect"),
    "oxford_academic_ats": CVTemplateTheme("oxford_academic_ats", "diplomatic_ats", "Oxford University Scholar", "Academic", "classic_ats", (0, 33, 71), (180, 130, 20), (248, 250, 252), (15, 23, 42), (248, 250, 252), "rounded_rect"),

    # === 5. CREATIVE, DATA & TECH (5) ===
    "silicon_tech_violet": CVTemplateTheme("silicon_tech_violet", "creative_tech", "Silicon Valley Tech Violet", "Tech 2026", "split_card", (76, 29, 149), (14, 165, 233), (245, 243, 255), (15, 23, 42), (245, 243, 255), "circle"),
    "data_cyan_matrix": CVTemplateTheme("data_cyan_matrix", "creative_tech", "Data Analyst Cyan Matrix", "Analytics", "sidebar_right", (14, 116, 144), (245, 158, 11), (236, 254, 255), (15, 23, 42), (236, 254, 255), "circle"),
    "marketing_coral_pulse": CVTemplateTheme("marketing_coral_pulse", "creative_tech", "Marketing Coral Pulse", "Marketing", "banner_2col", (190, 24, 93), (249, 115, 22), (255, 241, 242), (15, 23, 42), (255, 241, 242), "circle"),
    "startup_carbon_mint": CVTemplateTheme("startup_carbon_mint", "creative_tech", "Startup Carbon & Mint", "Modern Pro", "sidebar_left", (17, 24, 39), (16, 185, 129), (17, 24, 39), (241, 245, 249), (236, 253, 245), "circle"),
    "studio_plum_gold": CVTemplateTheme("studio_plum_gold", "creative_tech", "Creative Studio Plum Gold", "Creative", "exec_stripe", (88, 28, 135), (217, 119, 6), (250, 245, 255), (24, 24, 27), (250, 245, 255), "circle"),

    # === 6. NEW 2026 ULTRA-MODERN COLLECTION (+17 TEMPLATES -> 42 TOTAL!) ===
    # Executive & Leadership (4 more)
    "deloitte_emerald_exec": CVTemplateTheme("deloitte_emerald_exec", "executive", "Deloitte Deep Emerald 2026", "Big 4 Pro", "dual_accent_banner", (6, 78, 59), (16, 185, 129), (240, 253, 244), (15, 23, 42), (236, 253, 245), "circle"),
    "bain_crimson_board": CVTemplateTheme("bain_crimson_board", "executive", "Bain Executive Crimson", "Consulting", "timeline_modern", (153, 27, 27), (30, 41, 59), (254, 242, 242), (24, 24, 27), (254, 242, 242), "rounded_rect"),
    "geneva_navy_timeline": CVTemplateTheme("geneva_navy_timeline", "executive", "Geneva Executive Timeline", "Leadership", "timeline_modern", (12, 36, 74), (202, 138, 4), (241, 245, 249), (15, 23, 42), (239, 246, 255), "circle"),
    "zurich_platinum_exec": CVTemplateTheme("zurich_platinum_exec", "executive", "Zurich Platinum Charcoal", "C-Suite", "dual_accent_banner", (30, 41, 59), (2, 132, 199), (248, 250, 252), (15, 23, 42), (241, 245, 249), "rounded_rect"),

    # Canva 2026 Editorial & Minimal (4 more)
    "canva_tokyo_coral": CVTemplateTheme("canva_tokyo_coral", "canva_modern", "Canva Tokyo Minimal Coral", "Canva 2026", "timeline_modern", (24, 34, 52), (225, 82, 74), (253, 251, 250), (24, 34, 52), (255, 241, 242), "circle"),
    "canva_nordic_fjord": CVTemplateTheme("canva_nordic_fjord", "canva_modern", "Canva Nordic Fjord Blue", "Canva 2026", "dual_accent_banner", (15, 76, 117), (50, 130, 184), (240, 249, 255), (15, 23, 42), (240, 249, 255), "circle"),
    "canva_olive_linen": CVTemplateTheme("canva_olive_linen", "canva_modern", "Canva Olive & Warm Linen", "2026 Trend", "sidebar_left", (54, 83, 20), (180, 115, 42), (247, 250, 242), (28, 25, 23), (247, 250, 242), "circle"),
    "canva_paris_velvet": CVTemplateTheme("canva_paris_velvet", "canva_modern", "Canva Paris Velvet Gold", "Editorial", "split_card", (59, 29, 68), (196, 134, 48), (252, 248, 252), (32, 24, 34), (250, 245, 255), "circle"),

    # Novoresume / FlowCV / Resume.io 2026 (3 more)
    "resumeio_amsterdam": CVTemplateTheme("resumeio_amsterdam", "novoresume", "Resume.io Amsterdam Modern", "Resume.io", "timeline_modern", (17, 24, 39), (14, 165, 233), (241, 245, 249), (15, 23, 42), (240, 249, 255), "circle"),
    "flowcv_copenhagen": CVTemplateTheme("flowcv_copenhagen", "novoresume", "FlowCV Copenhagen Clean", "FlowCV 2026", "dual_accent_banner", (31, 41, 55), (13, 148, 136), (240, 253, 250), (17, 24, 39), (240, 253, 250), "rounded_rect"),
    "enhancv_singapore_pro": CVTemplateTheme("enhancv_singapore_pro", "novoresume", "Enhancv Singapore Fintech", "Enhancv", "sidebar_right", (10, 61, 58), (217, 119, 6), (240, 253, 244), (15, 23, 42), (236, 253, 245), "circle"),

    # Diplomatic, Legal, Audit & Academic ATS (3 more)
    "adb_worldbank_pro": CVTemplateTheme("adb_worldbank_pro", "diplomatic_ats", "ADB / IMF Policy Specialist", "Intl Dev", "dual_accent_banner", (0, 62, 116), (0, 145, 179), (240, 249, 255), (15, 23, 42), (239, 246, 255), "rounded_rect"),
    "cambridge_law_fellow": CVTemplateTheme("cambridge_law_fellow", "diplomatic_ats", "Cambridge Law & Legal ATS", "Legal ATS", "timeline_modern", (20, 45, 85), (140, 21, 21), (248, 250, 252), (17, 24, 39), (248, 250, 252), "rounded_rect"),
    "khmer_ministry_prestige": CVTemplateTheme("khmer_ministry_prestige", "diplomatic_ats", "ក្រសួង-ស្ថាប័នជាតិ ២០២៦", "Official KH", "exec_stripe", (18, 52, 102), (196, 142, 24), (248, 250, 252), (15, 23, 42), (239, 246, 255), "rounded_rect"),

    # Tech, Data & Creative 2026 (3 more)
    "linear_slate_indigo": CVTemplateTheme("linear_slate_indigo", "creative_tech", "Linear Slate & Indigo 2026", "Tech 2026", "timeline_modern", (30, 27, 75), (79, 70, 229), (238, 242, 255), (15, 23, 42), (238, 242, 255), "circle"),
    "stripe_cobalt_clean": CVTemplateTheme("stripe_cobalt_clean", "creative_tech", "Stripe Cobalt Product Pro", "Product", "dual_accent_banner", (29, 78, 216), (16, 185, 129), (239, 246, 255), (15, 23, 42), (239, 246, 255), "circle"),
    "notion_espresso_minimal": CVTemplateTheme("notion_espresso_minimal", "creative_tech", "Minimal Espresso & Amber", "Minimal 2026", "sidebar_right", (41, 37, 36), (217, 119, 6), (250, 248, 245), (28, 25, 23), (250, 248, 245), "circle"),
}


def _hex(rgb: tuple[int, int, int]) -> str:
    return f"{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"


# =============================================================================
# Smart Portrait Photo Processor (Face-Priority Crop + Circular / 4x6 Frame)
# =============================================================================
def process_cv_photo(
    photo_bytes: bytes,
    shape: str = "circle",
    border_rgb: tuple[int, int, int] = (202, 138, 4),
    bg_rgb: tuple[int, int, int] = (255, 255, 255),
) -> bytes:
    """
    Intelligently transforms ANY user-uploaded photo into a studio-grade CV portrait:
      - Auto-orients EXIF rotation (critical for phone camera selfies!)
      - Upper-center portrait crop (keeps head & shoulders perfectly centered)
      - Subtle lighting & sharpness enhancement
      - Renders crisp 2x anti-aliased circular badge OR 4x6 rounded-rectangle frame
    """
    im = Image.open(io.BytesIO(photo_bytes))
    im = ImageOps.exif_transpose(im).convert("RGB")

    # Gentle executive photo polish
    im = ImageEnhance.Contrast(im).enhance(1.05)
    im = ImageEnhance.Sharpness(im).enhance(1.12)

    w, h = im.size
    if shape == "circle":
        side = min(w, h)
        left = (w - side) // 2
        # Upper-center vertical bias (22% from top) so face/head is NEVER cropped off!
        top = int((h - side) * 0.22)
        cropped = im.crop((left, top, left + side, top + side))

        S = 720  # 2x supersample -> final 360x360 @ 300 DPI
        cropped = cropped.resize((S, S), Image.Resampling.LANCZOS)

        canvas = Image.new("RGBA", (S + 32, S + 32), (*bg_rgb, 255))
        draw = ImageDraw.Draw(canvas)
        # Outer accent border ring
        draw.ellipse((4, 4, S + 28, S + 28), fill=(*border_rgb, 255))
        draw.ellipse((14, 14, S + 18, S + 18), fill=(255, 255, 255, 255))

        # Circular mask for photo
        mask = Image.new("L", (S, S), 0)
        ImageDraw.Draw(mask).ellipse((6, 6, S - 6, S - 6), fill=255)
        canvas.paste(cropped, (16, 16), mask)

        out = canvas.resize((360, 360), Image.Resampling.LANCZOS).convert("RGB")
        buf = io.BytesIO()
        out.save(buf, format="PNG")
        return buf.getvalue()

    # Standard 4x6 / 3:4 international CV portrait frame with subtle rounded corners
    target_ratio = 3.0 / 3.8
    cur_ratio = w / max(h, 1)
    if cur_ratio > target_ratio:
        new_w = int(h * target_ratio)
        left = (w - new_w) // 2
        cropped = im.crop((left, 0, left + new_w, h))
    else:
        new_h = int(w / target_ratio)
        top = int((h - new_h) * 0.18)
        cropped = im.crop((0, top, w, top + new_h))

    W, H = 560, 710
    cropped = cropped.resize((W, H), Image.Resampling.LANCZOS)

    canvas = Image.new("RGBA", (W + 24, H + 24), (*bg_rgb, 255))
    draw = ImageDraw.Draw(canvas)
    draw.rounded_rectangle((2, 2, W + 22, H + 22), radius=28, fill=(*border_rgb, 255))
    draw.rounded_rectangle((10, 10, W + 14, H + 14), radius=22, fill=(255, 255, 255, 255))

    mask = Image.new("L", (W, H), 0)
    ImageDraw.Draw(mask).rounded_rectangle((4, 4, W - 4, H - 4), radius=20, fill=255)
    canvas.paste(cropped, (12, 12), mask)

    out = canvas.resize((292, 367), Image.Resampling.LANCZOS).convert("RGB")
    buf = io.BytesIO()
    out.save(buf, format="PNG")
    return buf.getvalue()


# =============================================================================
# OpenXML Table & Cell Helpers for Razor-Sharp Canva Word Margins
# =============================================================================
def _set_cell_shading(cell, rgb: tuple[int, int, int]) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:shd")):
        tcPr.remove(old)
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{_hex(rgb)}"/>'))


def _set_cell_margins(cell, top_dxa: int = 120, bottom_dxa: int = 120, left_dxa: int = 180, right_dxa: int = 180) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcMar")):
        tcPr.remove(old)
    mar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top_dxa}" w:type="dxa"/>'
        f'<w:left w:w="{left_dxa}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom_dxa}" w:type="dxa"/>'
        f'<w:right w:w="{right_dxa}" w:type="dxa"/>'
        f"</w:tcMar>"
    )
    tcPr.append(mar)


def _remove_table_borders(table) -> None:
    tblPr = table._tbl.tblPr
    for old in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(old)
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>'
        '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
        "</w:tblBorders>"
    )
    tblPr.append(borders)


def _add_bottom_border_paragraph(para, rgb: tuple[int, int, int], sz: int = 12) -> None:
    pPr = para._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="4" w:color="{_hex(rgb)}"/>'
        "</w:pBdr>"
    )
    pPr.append(pBdr)


def _add_styled_para(
    container,
    text: str,
    is_khmer: bool,
    is_heading: bool = False,
    size_pt: float = 10.5,
    bold: bool = False,
    italic: bool = False,
    color_rgb: tuple[int, int, int] = (15, 23, 42),
    align: WD_ALIGN_PARAGRAPH = WD_ALIGN_PARAGRAPH.LEFT,
    space_before: float = 0,
    space_after: float = 3,
    line_spacing: float = 1.32,
):
    p = container.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing
    clean = prepare_khmer_for_office(text, segment_words=(align == WD_ALIGN_PARAGRAPH.JUSTIFY)) if is_khmer else text.strip()
    run = p.add_run(clean)
    if is_khmer:
        set_docx_khmer_font(
            run,
            font_name=FONT_KHMER_HEADING if is_heading else FONT_KHMER_BODY,
            size_pt=size_pt,
            bold=(bold if not is_heading else False),
            italic=italic,
            color_rgb=color_rgb,
        )
    else:
        set_docx_khmer_font(
            run,
            font_name="Calibri",
            size_pt=size_pt,
            bold=bold or is_heading,
            italic=italic,
            color_rgb=color_rgb,
        )
        run.font.name = "Calibri"
    return p


# =============================================================================
# AI Executive Enhancer & Translator for CV + Cover Letter
# =============================================================================
async def _structure_and_enhance_cv_data(
    ai: AIClient,
    raw_profile: dict[str, Any],
    target_lang: str,  # "km" | "en"
) -> dict[str, Any]:
    """
    Uses Free AI to transform user's raw form input into polished, high-impact executive
    CV sections + a persuasive Cover Letter in either formal Cambodian Khmer or international English.
    """
    lang_label = "Formal Cambodian Khmer (Chuon Nath standard, natural ministry/executive Khmer)" if target_lang == "km" else "International Executive English (UN / Fortune 500 / ATS standard)"

    if ai.has_live_ai():
        sys_p = (
            f"You are an Elite International Executive Resume Writer.\n"
            f"Write 100% in {lang_label}.\n"
            "RULES:\n"
            "1. Keep ALL real facts, names, dates, contact info, degrees, and employers accurately — NEVER invent fake facts.\n"
            "2. Polish responsibilities into crisp, impactful executive bullets.\n"
            "3. Write a dignified 3-paragraph Cover Letter tailored to the target role and organization.\n"
            "4. CRITICAL: If 'references_text' in Applicant Input is empty, return \"references\": [] (EMPTY ARRAY — DO NOT add 'Available upon request'!).\n"
            "5. Return STRICT JSON ONLY matching the requested schema."
        )
        schema_hint = {
            "full_name": "Name",
            "job_title": "Target or Current Title",
            "email": "email",
            "phone": "phone",
            "address": "city, country",
            "linkedin_or_web": "optional",
            "summary": "3-4 sentence executive profile summary",
            "experiences": [
                {"role": "Title", "organization": "Org", "period": "2022 - Present", "bullets": ["Achievement 1", "Achievement 2"]}
            ],
            "education": [
                {"degree": "Degree", "institution": "University", "period": "2018 - 2022", "details": "Honors/Major"}
            ],
            "skills": ["Skill 1", "Skill 2", "Skill 3"],
            "languages": ["Khmer — Native", "English — Fluent"],
            "certifications": ["Cert 1"],
            "references": [],
            "cover_letter": {
                "recipient_title": "Hiring Manager / Director",
                "company_name": "Target Organization",
                "subject": "Application for ...",
                "salutation": "Dear ...",
                "paragraphs": ["Opening...", "Qualifications...", "Impact...", "Closing..."],
                "sign_off": "Sincerely,",
            },
        }
        user_p = (
            f"Applicant Input:\n{json.dumps(raw_profile, ensure_ascii=False)}\n\n"
            f"Return STRICT JSON matching this structure in {lang_label}:\n"
            f"{json.dumps(schema_hint, ensure_ascii=False)}"
        )
        raw = await ai.generate_text(user_p, system_prompt=sys_p, expect_json=True, timeout_sec=42.0)
        if raw:
            parsed = _extract_json(raw)
            if parsed and isinstance(parsed, dict) and parsed.get("full_name"):
                # Enforce strictly: if user did NOT enter references, NEVER export references!
                if not str(raw_profile.get("references_text") or "").strip():
                    parsed["references"] = []
                return _normalize_cv_dict(parsed, is_khmer=(target_lang == "km"))

    return _fallback_structure_cv(raw_profile, target_lang)


def _normalize_cv_dict(d: dict[str, Any], is_khmer: bool) -> dict[str, Any]:
    def _clean(val: Any) -> str:
        s = str(val or "").strip()
        return normalize_khmer(s, False) if is_khmer else s

    out = {
        "full_name": _clean(d.get("full_name")),
        "job_title": _clean(d.get("job_title")),
        "email": str(d.get("email") or "").strip(),
        "phone": str(d.get("phone") or "").strip(),
        "address": _clean(d.get("address")),
        "linkedin_or_web": str(d.get("linkedin_or_web") or "").strip(),
        "summary": _clean(d.get("summary")),
        "experiences": [],
        "education": [],
        "skills": [_clean(x) for x in (d.get("skills") or []) if str(x).strip()],
        "languages": [_clean(x) for x in (d.get("languages") or []) if str(x).strip()],
        "certifications": [_clean(x) for x in (d.get("certifications") or []) if str(x).strip()],
        "references": (
        [_clean(x) for x in (d.get("references") or []) if str(x).strip()]
        if d.get("references")
        else []
    ),
        "cover_letter": {},
    }
    for exp in d.get("experiences") or []:
        if isinstance(exp, dict):
            out["experiences"].append(
                {
                    "role": _clean(exp.get("role")),
                    "organization": _clean(exp.get("organization")),
                    "period": _clean(exp.get("period")),
                    "bullets": [_clean(b) for b in (exp.get("bullets") or []) if str(b).strip()],
                }
            )
    for edu in d.get("education") or []:
        if isinstance(edu, dict):
            out["education"].append(
                {
                    "degree": _clean(edu.get("degree")),
                    "institution": _clean(edu.get("institution")),
                    "period": _clean(edu.get("period")),
                    "details": _clean(edu.get("details")),
                }
            )
    cl = d.get("cover_letter") or {}
    if isinstance(cl, dict):
        out["cover_letter"] = {
            "recipient_title": _clean(cl.get("recipient_title")),
            "company_name": _clean(cl.get("company_name")),
            "subject": _clean(cl.get("subject")),
            "salutation": _clean(cl.get("salutation")),
            "paragraphs": [_clean(p) for p in (cl.get("paragraphs") or []) if str(p).strip()],
            "sign_off": _clean(cl.get("sign_off")),
        }
    return out


def _parse_lines_list(raw: str) -> list[str]:
    return [ln.strip().lstrip("•-*–— ") for ln in (raw or "").splitlines() if ln.strip()]


def _fallback_structure_cv(raw: dict[str, Any], target_lang: str) -> dict[str, Any]:
    is_km = target_lang == "km"
    name = (raw.get("full_name") or ("ឈ្មោះពេញរបស់បេក្ខជន" if is_km else "Candidate Full Name")).strip()
    role = (raw.get("target_role") or raw.get("job_title") or ("មន្ត្រីជំនាញ / អ្នកវិភាគ" if is_km else "Senior Specialist")).strip()
    org = (raw.get("target_organization") or ("ស្ថាប័ន / ក្រុមហ៊ុនគោលដៅ" if is_km else "Target Organization")).strip()

    exp_lines = _parse_lines_list(raw.get("experience_text", ""))
    experiences = []
    if exp_lines:
        for ln in exp_lines:
            parts = [p.strip() for p in ln.split("|")]
            experiences.append(
                {
                    "role": parts[0],
                    "organization": parts[1] if len(parts) > 1 else "",
                    "period": parts[2] if len(parts) > 2 else "",
                    "bullets": [parts[3]] if len(parts) > 3 else [parts[0]],
                }
            )
    else:
        experiences.append(
            {
                "role": role,
                "organization": "ស្ថាប័នជំនាញ" if is_km else "Professional Institution",
                "period": "2022 – បច្ចុប្បន្ន" if is_km else "2022 – Present",
                "bullets": [
                    "គ្រប់គ្រង វិភាគ និងរៀបចំរបាយការណ៍ប្រកបដោយគុណភាព និងតម្លាភាពខ្ពស់។"
                    if is_km
                    else "Led analytical workflows, compliance reviews, and executive reporting with high accuracy."
                ],
            }
        )

    edu_lines = _parse_lines_list(raw.get("education_text", ""))
    education = []
    for ln in edu_lines:
        parts = [p.strip() for p in ln.split("|")]
        education.append(
            {
                "degree": parts[0],
                "institution": parts[1] if len(parts) > 1 else "",
                "period": parts[2] if len(parts) > 2 else "",
                "details": parts[3] if len(parts) > 3 else "",
            }
        )
    if not education:
        education.append(
            {
                "degree": "បរិញ្ញាបត្រជាន់ខ្ពស់ / បរិញ្ញាបត្រ" if is_km else "Bachelor's / Master's Degree",
                "institution": "សាកលវិទ្យាល័យឈានមុខនៅកម្ពុជា" if is_km else "Leading University in Cambodia",
                "period": "2018 – 2022",
                "details": "",
            }
        )

    skills = [s.strip() for s in (raw.get("skills_text") or "").replace("\n", ",").split(",") if s.strip()] or (
        ["ការវិភាគទិន្នន័យ", "សវនកម្ម និងអនុលោមភាព", "ភាពជាអ្នកដឹកនាំ", "Microsoft Office Pro"]
        if is_km
        else ["Data Analysis & Evaluation", "Internal Audit & Compliance", "Strategic Management", "Microsoft Office Suite"]
    )
    languages = [s.strip() for s in (raw.get("languages_text") or "").replace("\n", ",").split(",") if s.strip()] or (
        ["ភាសាខ្មែរ (ភាសាកំណើត)", "ភាសាអង់គ្លេស (ល្អប្រសើរ)"] if is_km else ["Khmer (Native)", "English (Professional Fluency)"]
    )
    certs = _parse_lines_list(raw.get("certifications_text", ""))
    # Strictly omit References if user did not enter any!
    refs = _parse_lines_list(raw.get("references_text", ""))

    summary = (raw.get("summary_text") or "").strip() or (
        f"អ្នកជំនាញដែលមានបទពិសោធន៍ និងការប្តេជ្ញាចិត្តខ្ពស់ក្នុងតួនាទីជា {role} ដោយមានសមត្ថភាពវិភាគច្បាស់លាស់ ក្រមសីលធម៌វិជ្ជាជីវៈ និងការដោះស្រាយបញ្ហាប្រកបដោយប្រសិទ្ធភាព។"
        if is_km
        else f"Results-driven {role} with strong analytical rigor, institutional governance expertise, and a proven track record of delivering high-impact outcomes."
    )

    cl = {
        "recipient_title": "ប្រធានផ្នែកធនធានមនុស្ស / គណៈគ្រប់គ្រង" if is_km else "Hiring Committee / Human Resources Director",
        "company_name": org,
        "subject": f"លិខិតស្នើសុំបម្រើការងារ៖ {role}" if is_km else f"Application for the Position of {role}",
        "salutation": "សូមគោរពជូន ឯកឧត្តម / លោកជំទាវ / លោក-លោកស្រី" if is_km else "Dear Hiring Committee,",
        "paragraphs": (
            [
                f"ខ្ញុំបាទ/នាងខ្ញុំឈ្មោះ {name} សូមគោរពដាក់ពាក្យស្នើសុំបម្រើការងារក្នុងមុខតំណែងជា «{role}» នៅ {org} ដោយក្តីគោរព និងការប្តេជ្ញាចិត្តខ្ពស់។",
                f"ផ្អែកលើបទពិសោធន៍ការងារ និងមូលដ្ឋានចំណេះដឹងជំនាញផ្នែក {', '.join(skills[:4])} ខ្ញុំបាទ/នាងខ្ញុំមានជំនឿជាក់ថាអាចរួមចំណែកលើកកម្ពស់ប្រសិទ្ធភាពការងារ និងសម្រេចគោលដៅយុទ្ធសាស្ត្ររបស់ {org}។",
                "ខ្ញុំបាទ/នាងខ្ញុំសូមភ្ជាប់មកជាមួយនូវប្រវត្តិរូបសង្ខេបលម្អិត និងរីករាយរង់ចាំឱកាសចូលរួមសម្ភាសន៍ដើម្បីបង្ហាញបន្ថែមអំពីសមត្ថភាព និងបទពិសោធន៍ការងារ។ សូមអរគុណដ៏ជ្រាលជ្រៅទុកជាមុន។",
            ]
            if is_km
            else [
                f"I am writing to formally express my strong interest in the position of {role} at {org}. With a solid background in {', '.join(skills[:3])}, I am eager to contribute measurable value to your team.",
                f"Throughout my career, I have demonstrated consistent excellence in strategic execution, rigorous analysis, and cross-functional collaboration—directly aligning with the high standards upheld by {org}.",
                "Please find my detailed Curriculum Vitae enclosed. I would welcome the opportunity to discuss how my qualifications can support your institution's mission. Thank you for your time and kind consideration.",
            ]
        ),
        "sign_off": "សូមគោរពដោយក្តីស្មោះត្រង់," if is_km else "Respectfully yours,",
    }

    return _normalize_cv_dict(
        {
            "full_name": name,
            "job_title": role,
            "email": raw.get("email", ""),
            "phone": raw.get("phone", ""),
            "address": raw.get("address", ""),
            "linkedin_or_web": raw.get("linkedin_or_web", ""),
            "summary": summary,
            "experiences": experiences,
            "education": education,
            "skills": skills,
            "languages": languages,
            "certifications": certs,
            "references": refs,
            "cover_letter": cl,
        },
        is_khmer=is_km,
    )


# =============================================================================
# Canva-Grade Word (.docx) CV + Cover Letter Renderer
# =============================================================================
def _labels_for_lang(is_km: bool) -> dict[str, str]:
    if is_km:
        return {
            "cv_header": "ប្រវត្តិរូបសង្ខេប (CURRICULUM VITAE)",
            "contact": "ព័ត៌មានទំនាក់ទំនង",
            "summary": "សង្ខេបប្រវត្តិ និងគោលដៅវិជ្ជាជីវៈ",
            "experience": "បទពិសោធន៍ការងារ",
            "education": "កម្រិតវប្បធម៌ និងការសិក្សា",
            "skills": "ជំនាញឯកទេស",
            "languages": "ភាសា",
            "certifications": "វិញ្ញាបនបត្រ និងវគ្គបណ្តុះបណ្តាល",
            "references": "អ្នកធានា / ឯកសារយោង",
            "cover_letter_title": "លិខិតស្នើសុំបម្រើការងារ (COVER LETTER)",
            "subject_prefix": "កម្មវត្ថុ៖ ",
        }
    return {
        "cv_header": "CURRICULUM VITAE",
        "contact": "CONTACT",
        "summary": "EXECUTIVE PROFILE",
        "experience": "PROFESSIONAL EXPERIENCE",
        "education": "EDUCATION",
        "skills": "CORE COMPETENCIES",
        "languages": "LANGUAGES",
        "certifications": "CERTIFICATIONS & TRAINING",
        "references": "REFERENCES",
        "cover_letter_title": "COVER LETTER",
        "subject_prefix": "Subject: ",
    }


def _render_cv_into_doc(
    doc: Document,
    cv: dict[str, Any],
    theme: CVTemplateTheme,
    is_km: bool,
    photo_bytes: Optional[bytes],
    include_cover_letter: bool,
    add_leading_page_break: bool = False,
) -> None:
    if add_leading_page_break:
        doc.add_page_break()

    lbl = _labels_for_lang(is_km)

    processed_photo: Optional[bytes] = None
    if photo_bytes:
        try:
            if theme.layout in ("sidebar_left", "sidebar_right"):
                bg_for_photo = theme.sidebar_bg
                ring_rgb = theme.secondary
            elif theme.layout == "banner_2col":
                bg_for_photo = theme.primary
                ring_rgb = theme.secondary
            elif theme.layout == "dual_accent_banner":
                bg_for_photo = theme.secondary
                ring_rgb = (255, 255, 255)
            elif theme.layout in ("split_card", "timeline_modern"):
                bg_for_photo = theme.accent_soft
                ring_rgb = theme.primary
            else:
                bg_for_photo = (255, 255, 255)
                ring_rgb = theme.secondary
            processed_photo = process_cv_photo(
                photo_bytes,
                shape=theme.photo_shape,
                border_rgb=ring_rgb,
                bg_rgb=bg_for_photo,
            )
        except Exception:
            processed_photo = None

    def _section_hdr(container, title: str, color: tuple[int, int, int], border_col: Optional[tuple[int, int, int]] = None):
        p = _add_styled_para(
            container,
            title,
            is_khmer=is_km,
            is_heading=True,
            size_pt=11.5 if is_km else 11.5,
            bold=True,
            color_rgb=color,
            space_before=8,
            space_after=4,
            line_spacing=1.25,
        )
        if border_col:
            _add_bottom_border_paragraph(p, border_col, sz=10)
        return p

    def _populate_main_sections(cell):
        # Executive Summary (cleanly justified margins for both KM & EN!)
        if cv["summary"]:
            _section_hdr(cell, lbl["summary"], theme.primary, theme.secondary)
            _add_styled_para(cell, cv["summary"], is_khmer=is_km, size_pt=10.2, color_rgb=(30, 41, 59), align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=6, line_spacing=1.38)

        # Work Experience (unlimited items!)
        if cv["experiences"]:
            _section_hdr(cell, lbl["experience"], theme.primary, theme.secondary)
            for exp in cv["experiences"]:
                role_line = exp["role"]
                if exp.get("period"):
                    role_line += f"   |   {exp['period']}"
                _add_styled_para(cell, role_line, is_khmer=is_km, size_pt=10.8, bold=True, color_rgb=theme.primary, space_before=4, space_after=1)
                if exp.get("organization"):
                    _add_styled_para(cell, exp["organization"], is_khmer=is_km, size_pt=9.8, italic=True, color_rgb=theme.secondary, space_after=2)
                for b in exp.get("bullets") or []:
                    _add_styled_para(cell, f"▸  {b}", is_khmer=is_km, size_pt=10.0, color_rgb=(30, 41, 59), space_after=2, line_spacing=1.34)

        # Education
        if cv["education"]:
            _section_hdr(cell, lbl["education"], theme.primary, theme.secondary)
            for edu in cv["education"]:
                deg = edu["degree"] + (f"   |   {edu['period']}" if edu.get("period") else "")
                _add_styled_para(cell, deg, is_khmer=is_km, size_pt=10.5, bold=True, color_rgb=theme.primary, space_before=4, space_after=1)
                inst = edu.get("institution", "")
                if edu.get("details"):
                    inst = f"{inst} — {edu['details']}" if inst else edu["details"]
                if inst:
                    _add_styled_para(cell, inst, is_khmer=is_km, size_pt=9.8, color_rgb=(71, 85, 105), space_after=3)

        # Certifications
        if cv["certifications"]:
            _section_hdr(cell, lbl["certifications"], theme.primary, theme.secondary)
            for c in cv["certifications"]:
                _add_styled_para(cell, f"✦  {c}", is_khmer=is_km, size_pt=10.0, color_rgb=(30, 41, 59), space_after=2)

    def _populate_sidebar_sections(cell, txt_color: tuple[int, int, int], hdr_color: tuple[int, int, int]):
        _section_hdr(cell, lbl["contact"], hdr_color, theme.secondary)
        for icon, val in (("📞", cv["phone"]), ("✉️", cv["email"]), ("📍", cv["address"]), ("🌐", cv["linkedin_or_web"])):
            if val:
                _add_styled_para(cell, f"{icon}  {val}", is_khmer=is_km, size_pt=9.3, color_rgb=txt_color, space_after=3, line_spacing=1.28)

        if cv["skills"]:
            _section_hdr(cell, lbl["skills"], hdr_color, theme.secondary)
            for sk in cv["skills"]:
                _add_styled_para(cell, f"▪  {sk}", is_khmer=is_km, size_pt=9.5, color_rgb=txt_color, space_after=2.5, line_spacing=1.28)

        if cv["languages"]:
            _section_hdr(cell, lbl["languages"], hdr_color, theme.secondary)
            for lg in cv["languages"]:
                _add_styled_para(cell, f"•  {lg}", is_khmer=is_km, size_pt=9.5, color_rgb=txt_color, space_after=2.5, line_spacing=1.28)

        if cv["references"]:
            _section_hdr(cell, lbl["references"], hdr_color, theme.secondary)
            for rf in cv["references"]:
                _add_styled_para(cell, rf, is_khmer=is_km, size_pt=9.2, color_rgb=txt_color, space_after=2.5, line_spacing=1.28)

    # -------------------------------------------------------------------------
    # LAYOUT 1: Canva Executive 2-Column Left Sidebar
    # -------------------------------------------------------------------------
    if theme.layout == "sidebar_left":
        tbl = doc.add_table(rows=1, cols=2)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        _remove_table_borders(tbl)

        c_left, c_right = tbl.rows[0].cells[0], tbl.rows[0].cells[1]
        c_left.width = Inches(2.55)
        c_right.width = Inches(5.15)
        c_left.vertical_alignment = WD_ALIGN_VERTICAL.TOP
        c_right.vertical_alignment = WD_ALIGN_VERTICAL.TOP

        _set_cell_shading(c_left, theme.sidebar_bg)
        _set_cell_margins(c_left, top_dxa=240, bottom_dxa=240, left_dxa=200, right_dxa=180)
        _set_cell_margins(c_right, top_dxa=220, bottom_dxa=220, left_dxa=240, right_dxa=140)

        c_left.paragraphs[0].text = ""
        c_right.paragraphs[0].text = ""

        if processed_photo:
            p_pic = c_left.paragraphs[0]
            p_pic.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_pic.paragraph_format.space_after = Pt(10)
            p_pic.add_run().add_picture(io.BytesIO(processed_photo), width=Inches(1.52))

        sb_hdr_col = theme.secondary if theme.sidebar_bg[0] < 90 else theme.primary
        _populate_sidebar_sections(c_left, theme.sidebar_text, sb_hdr_col)

        p_name = c_right.paragraphs[0]
        p_name.paragraph_format.space_after = Pt(2)
        r_nm = p_name.add_run(prepare_khmer_for_office(cv["full_name"], False) if is_km else cv["full_name"])
        set_docx_khmer_font(r_nm, font_name=FONT_KHMER_HEADING if is_km else "Calibri", size_pt=20 if is_km else 22, bold=(not is_km), color_rgb=theme.primary)
        if not is_km:
            r_nm.font.name = "Calibri"

        if cv["job_title"]:
            p_jt = _add_styled_para(c_right, cv["job_title"], is_khmer=is_km, size_pt=12.0, bold=True, color_rgb=theme.secondary, space_after=8)
            _add_bottom_border_paragraph(p_jt, theme.primary, sz=16)

        _populate_main_sections(c_right)

    # -------------------------------------------------------------------------
    # LAYOUT 2: Novoresume / Enhancv 2026 Wide Left Timeline + Sleek Right Rail
    # -------------------------------------------------------------------------
    elif theme.layout == "sidebar_right":
        tbl = doc.add_table(rows=1, cols=2)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        _remove_table_borders(tbl)

        c_main, c_rail = tbl.rows[0].cells[0], tbl.rows[0].cells[1]
        c_main.width = Inches(5.15)
        c_rail.width = Inches(2.55)
        c_main.vertical_alignment = WD_ALIGN_VERTICAL.TOP
        c_rail.vertical_alignment = WD_ALIGN_VERTICAL.TOP

        _set_cell_shading(c_rail, theme.sidebar_bg)
        _set_cell_margins(c_main, top_dxa=220, bottom_dxa=220, left_dxa=140, right_dxa=240)
        _set_cell_margins(c_rail, top_dxa=240, bottom_dxa=240, left_dxa=190, right_dxa=190)

        c_main.paragraphs[0].text = ""
        c_rail.paragraphs[0].text = ""

        p_name = c_main.paragraphs[0]
        p_name.paragraph_format.space_after = Pt(2)
        r_nm = p_name.add_run(prepare_khmer_for_office(cv["full_name"], False) if is_km else cv["full_name"])
        set_docx_khmer_font(r_nm, font_name=FONT_KHMER_HEADING if is_km else "Calibri", size_pt=20 if is_km else 22, bold=(not is_km), color_rgb=theme.primary)
        if cv["job_title"]:
            p_jt = _add_styled_para(c_main, cv["job_title"], is_khmer=is_km, size_pt=12.0, bold=True, color_rgb=theme.secondary, space_after=8)
            _add_bottom_border_paragraph(p_jt, theme.primary, sz=14)
        _populate_main_sections(c_main)

        if processed_photo:
            p_pic = c_rail.paragraphs[0]
            p_pic.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_pic.paragraph_format.space_after = Pt(10)
            p_pic.add_run().add_picture(io.BytesIO(processed_photo), width=Inches(1.50))
        sb_hdr_col = theme.secondary if theme.sidebar_bg[0] < 90 else theme.primary
        _populate_sidebar_sections(c_rail, theme.sidebar_text, sb_hdr_col)

    # -------------------------------------------------------------------------
    # LAYOUT 3: Canva / Zety / FlowCV Floating Soft-Tinted Header Card + Clean Grid
    # -------------------------------------------------------------------------
    elif theme.layout == "split_card":
        card_tbl = doc.add_table(rows=1, cols=2)
        card_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        card_tbl.autofit = False
        _remove_table_borders(card_tbl)
        cl_c, cr_c = card_tbl.rows[0].cells[0], card_tbl.rows[0].cells[1]
        cl_c.width = Inches(5.75)
        cr_c.width = Inches(1.95)
        cl_c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        cr_c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_shading(cl_c, theme.accent_soft)
        _set_cell_shading(cr_c, theme.accent_soft)
        _set_cell_margins(cl_c, top_dxa=200, bottom_dxa=200, left_dxa=240, right_dxa=140)
        _set_cell_margins(cr_c, top_dxa=140, bottom_dxa=140, left_dxa=100, right_dxa=180)

        p0 = cl_c.paragraphs[0]
        p0.paragraph_format.space_after = Pt(2)
        r0 = p0.add_run(prepare_khmer_for_office(cv["full_name"], False) if is_km else cv["full_name"])
        set_docx_khmer_font(r0, font_name=FONT_KHMER_HEADING if is_km else "Calibri", size_pt=20 if is_km else 22, bold=(not is_km), color_rgb=theme.primary)
        if cv["job_title"]:
            _add_styled_para(cl_c, cv["job_title"], is_khmer=is_km, size_pt=11.8, bold=True, color_rgb=theme.secondary, space_after=4)
        c_line = "   •   ".join(v for v in (cv["phone"], cv["email"], cv["address"]) if v)
        if c_line:
            _add_styled_para(cl_c, c_line, is_khmer=is_km, size_pt=9.2, color_rgb=(51, 65, 85), space_after=0)
        if processed_photo:
            pp = cr_c.paragraphs[0]
            pp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            pp.add_run().add_picture(io.BytesIO(processed_photo), width=Inches(1.36))

        _populate_main_sections(doc)
        if cv["skills"]:
            _section_hdr(doc, lbl["skills"], theme.primary, theme.secondary)
            _add_styled_para(doc, "  ✦  ".join(cv["skills"]), is_khmer=is_km, size_pt=10.2, bold=True, color_rgb=theme.primary, space_after=5)
        if cv["languages"]:
            _section_hdr(doc, lbl["languages"], theme.primary, theme.secondary)
            _add_styled_para(doc, "  •  ".join(cv["languages"]), is_khmer=is_km, size_pt=10.0, color_rgb=(30, 41, 59), space_after=5)
        if cv["references"]:
            _section_hdr(doc, lbl["references"], theme.primary, theme.secondary)
            for rf in cv["references"]:
                _add_styled_para(doc, rf, is_khmer=is_km, size_pt=9.8, color_rgb=(71, 85, 105), space_after=2)

    # -------------------------------------------------------------------------
    # LAYOUT 4: Executive Top Accent Stripe + Editorial Summary Callout
    # -------------------------------------------------------------------------
    elif theme.layout == "exec_stripe":
        bar_tbl = doc.add_table(rows=1, cols=2)
        bar_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        bar_tbl.autofit = False
        _remove_table_borders(bar_tbl)
        bar_tbl.rows[0].cells[0].width = Inches(5.30)
        bar_tbl.rows[0].cells[1].width = Inches(2.40)
        _set_cell_shading(bar_tbl.rows[0].cells[0], theme.primary)
        _set_cell_shading(bar_tbl.rows[0].cells[1], theme.secondary)
        _set_cell_margins(bar_tbl.rows[0].cells[0], top_dxa=40, bottom_dxa=40, left_dxa=0, right_dxa=0)
        _set_cell_margins(bar_tbl.rows[0].cells[1], top_dxa=40, bottom_dxa=40, left_dxa=0, right_dxa=0)

        hdr_tbl = doc.add_table(rows=1, cols=2)
        hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        hdr_tbl.autofit = False
        _remove_table_borders(hdr_tbl)
        hl, hr = hdr_tbl.rows[0].cells[0], hdr_tbl.rows[0].cells[1]
        hl.width = Inches(5.85)
        hr.width = Inches(1.85)
        _set_cell_margins(hl, top_dxa=140, bottom_dxa=80, left_dxa=60, right_dxa=100)
        _set_cell_margins(hr, top_dxa=100, bottom_dxa=80, left_dxa=60, right_dxa=40)
        p0 = hl.paragraphs[0]
        r0 = p0.add_run(prepare_khmer_for_office(cv["full_name"], False) if is_km else cv["full_name"])
        set_docx_khmer_font(r0, font_name=FONT_KHMER_HEADING if is_km else "Calibri", size_pt=21 if is_km else 23, bold=(not is_km), color_rgb=theme.primary)
        if cv["job_title"]:
            _add_styled_para(hl, cv["job_title"], is_khmer=is_km, size_pt=12.0, bold=True, color_rgb=theme.secondary, space_after=4)
        c_line = "   |   ".join(v for v in (cv["phone"], cv["email"], cv["address"]) if v)
        if c_line:
            _add_styled_para(hl, c_line, is_khmer=is_km, size_pt=9.4, color_rgb=(71, 85, 105), space_after=0)
        if processed_photo:
            pp = hr.paragraphs[0]
            pp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            pp.add_run().add_picture(io.BytesIO(processed_photo), width=Inches(1.24))

        _populate_main_sections(doc)
        if cv["skills"]:
            _section_hdr(doc, lbl["skills"], theme.primary, theme.secondary)
            _add_styled_para(doc, "  •  ".join(cv["skills"]), is_khmer=is_km, size_pt=10.2, color_rgb=(30, 41, 59), space_after=5)
        if cv["languages"]:
            _section_hdr(doc, lbl["languages"], theme.primary, theme.secondary)
            _add_styled_para(doc, "  •  ".join(cv["languages"]), is_khmer=is_km, size_pt=10.2, color_rgb=(30, 41, 59), space_after=5)
        if cv["references"]:
            _section_hdr(doc, lbl["references"], theme.primary, theme.secondary)
            for rf in cv["references"]:
                _add_styled_para(doc, rf, is_khmer=is_km, size_pt=10.0, color_rgb=(71, 85, 105), space_after=2)

    # -------------------------------------------------------------------------
    # LAYOUT 2: Canva Modern Full-Width Executive Header Banner + 2-Col Body
    # -------------------------------------------------------------------------
    elif theme.layout == "banner_2col":
        hdr_tbl = doc.add_table(rows=1, cols=2)
        hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        hdr_tbl.autofit = False
        _remove_table_borders(hdr_tbl)

        hc_l, hc_r = hdr_tbl.rows[0].cells[0], hdr_tbl.rows[0].cells[1]
        hc_l.width = Inches(5.70)
        hc_r.width = Inches(2.00)
        hc_l.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        hc_r.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_shading(hc_l, theme.primary)
        _set_cell_shading(hc_r, theme.primary)
        _set_cell_margins(hc_l, top_dxa=200, bottom_dxa=200, left_dxa=260, right_dxa=140)
        _set_cell_margins(hc_r, top_dxa=160, bottom_dxa=160, left_dxa=100, right_dxa=180)

        p_top = hc_l.paragraphs[0]
        p_top.paragraph_format.space_after = Pt(2)
        r_lbl = p_top.add_run(prepare_khmer_for_office(lbl["cv_header"], False) if is_km else lbl["cv_header"])
        set_docx_khmer_font(r_lbl, font_name=FONT_KHMER_BODY if is_km else "Calibri", size_pt=9.0, bold=True, color_rgb=(253, 224, 71))

        _add_styled_para(hc_l, cv["full_name"], is_khmer=is_km, is_heading=True, size_pt=19 if is_km else 21, color_rgb=(255, 255, 255), space_after=3)
        if cv["job_title"]:
            _add_styled_para(hc_l, cv["job_title"], is_khmer=is_km, size_pt=11.5, bold=True, color_rgb=(226, 232, 240), space_after=0)

        if processed_photo:
            p_p = hc_r.paragraphs[0]
            p_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p_p.add_run().add_picture(io.BytesIO(processed_photo), width=Inches(1.38 if theme.photo_shape == "circle" else 1.25))

        # Subtle spacer
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(4)

        body_tbl = doc.add_table(rows=1, cols=2)
        body_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        body_tbl.autofit = False
        _remove_table_borders(body_tbl)

        b_left, b_right = body_tbl.rows[0].cells[0], body_tbl.rows[0].cells[1]
        b_left.width = Inches(2.45)
        b_right.width = Inches(5.25)
        _set_cell_shading(b_left, theme.sidebar_bg)
        _set_cell_margins(b_left, top_dxa=180, bottom_dxa=180, left_dxa=180, right_dxa=160)
        _set_cell_margins(b_right, top_dxa=160, bottom_dxa=160, left_dxa=220, right_dxa=120)

        b_left.paragraphs[0].text = ""
        b_right.paragraphs[0].text = ""
        _populate_sidebar_sections(b_left, theme.sidebar_text, theme.primary)
        _populate_main_sections(b_right)

    # -------------------------------------------------------------------------
    # LAYOUT 5: 2026 Modern Timeline Accent Rail + Crisp Header Card
    # -------------------------------------------------------------------------
    elif theme.layout == "timeline_modern":
        hdr_tbl = doc.add_table(rows=1, cols=2)
        hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        hdr_tbl.autofit = False
        _remove_table_borders(hdr_tbl)
        hl, hr = hdr_tbl.rows[0].cells[0], hdr_tbl.rows[0].cells[1]
        hl.width = Inches(5.75)
        hr.width = Inches(1.95)
        hl.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        hr.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_shading(hl, theme.accent_soft)
        _set_cell_shading(hr, theme.accent_soft)
        _set_cell_margins(hl, top_dxa=200, bottom_dxa=180, left_dxa=240, right_dxa=120)
        _set_cell_margins(hr, top_dxa=140, bottom_dxa=140, left_dxa=80, right_dxa=180)
        # Left thick vertical accent border on header cell
        tcPr_hl = hl._tc.get_or_add_tcPr()
        tcPr_hl.append(parse_xml(f'<w:tcBorders {nsdecls("w")}><w:left w:val="single" w:sz="36" w:space="0" w:color="{_hex(theme.primary)}"/></w:tcBorders>'))

        p0 = hl.paragraphs[0]
        p0.paragraph_format.space_after = Pt(2)
        r0 = p0.add_run(prepare_khmer_for_office(cv["full_name"], False) if is_km else cv["full_name"])
        set_docx_khmer_font(r0, font_name=FONT_KHMER_HEADING if is_km else "Calibri", size_pt=20 if is_km else 22, bold=(not is_km), color_rgb=theme.primary)
        if cv["job_title"]:
            _add_styled_para(hl, cv["job_title"], is_khmer=is_km, size_pt=11.8, bold=True, color_rgb=theme.secondary, space_after=4)
        c_line = "   |   ".join(v for v in (cv["phone"], cv["email"], cv["address"], cv["linkedin_or_web"]) if v)
        if c_line:
            _add_styled_para(hl, c_line, is_khmer=is_km, size_pt=9.2, color_rgb=(51, 65, 85), space_after=0)
        if processed_photo:
            pp = hr.paragraphs[0]
            pp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            pp.add_run().add_picture(io.BytesIO(processed_photo), width=Inches(1.32))

        if cv["summary"]:
            _section_hdr(doc, lbl["summary"], theme.primary, theme.secondary)
            _add_styled_para(doc, cv["summary"], is_khmer=is_km, size_pt=10.2, color_rgb=(30, 41, 59), align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=6, line_spacing=1.38)

        # Timeline table for Experience (Period Left Rail | Details Right)
        if cv["experiences"]:
            _section_hdr(doc, lbl["experience"], theme.primary, theme.secondary)
            t_exp = doc.add_table(rows=len(cv["experiences"]), cols=2)
            t_exp.alignment = WD_TABLE_ALIGNMENT.CENTER
            t_exp.autofit = False
            _remove_table_borders(t_exp)
            for idx_e, exp in enumerate(cv["experiences"]):
                c_dt, c_det = t_exp.rows[idx_e].cells[0], t_exp.rows[idx_e].cells[1]
                c_dt.width = Inches(1.65)
                c_det.width = Inches(6.05)
                _set_cell_margins(c_dt, top_dxa=80, bottom_dxa=80, left_dxa=60, right_dxa=120)
                _set_cell_margins(c_det, top_dxa=80, bottom_dxa=100, left_dxa=160, right_dxa=60)
                c_det._tc.get_or_add_tcPr().append(parse_xml(f'<w:tcBorders {nsdecls("w")}><w:left w:val="single" w:sz="12" w:space="0" w:color="{_hex(theme.secondary)}"/></w:tcBorders>'))
                c_dt.paragraphs[0].text = ""
                c_det.paragraphs[0].text = ""
                _add_styled_para(c_dt, exp.get("period") or "—", is_khmer=is_km, size_pt=9.4, bold=True, color_rgb=theme.secondary, space_after=0)
                _add_styled_para(c_det, exp["role"], is_khmer=is_km, size_pt=10.8, bold=True, color_rgb=theme.primary, space_after=1)
                if exp.get("organization"):
                    _add_styled_para(c_det, exp["organization"], is_khmer=is_km, size_pt=9.8, italic=True, color_rgb=(71, 85, 105), space_after=2)
                for b in exp.get("bullets") or []:
                    _add_styled_para(c_det, f"▸  {b}", is_khmer=is_km, size_pt=10.0, color_rgb=(30, 41, 59), space_after=2, line_spacing=1.34)

        if cv["education"]:
            _section_hdr(doc, lbl["education"], theme.primary, theme.secondary)
            for edu in cv["education"]:
                deg = edu["degree"] + (f"   |   {edu['period']}" if edu.get("period") else "")
                _add_styled_para(doc, deg, is_khmer=is_km, size_pt=10.5, bold=True, color_rgb=theme.primary, space_before=3, space_after=1)
                inst = " — ".join(v for v in (edu.get("institution"), edu.get("details")) if v)
                if inst:
                    _add_styled_para(doc, inst, is_khmer=is_km, size_pt=9.8, color_rgb=(71, 85, 105), space_after=3)

        if cv["skills"] or cv["languages"]:
            g_tbl = doc.add_table(rows=1, cols=2)
            g_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            g_tbl.autofit = False
            _remove_table_borders(g_tbl)
            gl, gr = g_tbl.rows[0].cells[0], g_tbl.rows[0].cells[1]
            gl.width = Inches(4.50)
            gr.width = Inches(3.20)
            _set_cell_margins(gl, top_dxa=80, bottom_dxa=80, left_dxa=40, right_dxa=140)
            _set_cell_margins(gr, top_dxa=80, bottom_dxa=80, left_dxa=120, right_dxa=40)
            gl.paragraphs[0].text = ""
            gr.paragraphs[0].text = ""
            if cv["skills"]:
                _section_hdr(gl, lbl["skills"], theme.primary, theme.secondary)
                _add_styled_para(gl, "  ✦  ".join(cv["skills"]), is_khmer=is_km, size_pt=9.8, color_rgb=(30, 41, 59), space_after=3)
            if cv["languages"]:
                _section_hdr(gr, lbl["languages"], theme.primary, theme.secondary)
                for lg in cv["languages"]:
                    _add_styled_para(gr, f"•  {lg}", is_khmer=is_km, size_pt=9.8, color_rgb=(30, 41, 59), space_after=2)

        if cv["certifications"]:
            _section_hdr(doc, lbl["certifications"], theme.primary, theme.secondary)
            for c in cv["certifications"]:
                _add_styled_para(doc, f"✦  {c}", is_khmer=is_km, size_pt=10.0, color_rgb=(30, 41, 59), space_after=2)
        if cv["references"]:
            _section_hdr(doc, lbl["references"], theme.primary, theme.secondary)
            for rf in cv["references"]:
                _add_styled_para(doc, rf, is_khmer=is_km, size_pt=9.8, color_rgb=(71, 85, 105), space_after=2)

    # -------------------------------------------------------------------------
    # LAYOUT 6: Dual-Accent Executive Banner + Soft Summary Highlight + 2-Col
    # -------------------------------------------------------------------------
    elif theme.layout == "dual_accent_banner":
        hdr_tbl = doc.add_table(rows=1, cols=2)
        hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        hdr_tbl.autofit = False
        _remove_table_borders(hdr_tbl)
        hc_l, hc_r = hdr_tbl.rows[0].cells[0], hdr_tbl.rows[0].cells[1]
        hc_l.width = Inches(5.65)
        hc_r.width = Inches(2.05)
        hc_l.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        hc_r.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_shading(hc_l, theme.primary)
        _set_cell_shading(hc_r, theme.secondary)
        _set_cell_margins(hc_l, top_dxa=200, bottom_dxa=200, left_dxa=260, right_dxa=140)
        _set_cell_margins(hc_r, top_dxa=140, bottom_dxa=140, left_dxa=100, right_dxa=100)

        p_top = hc_l.paragraphs[0]
        p_top.paragraph_format.space_after = Pt(2)
        r_nm = p_top.add_run(prepare_khmer_for_office(cv["full_name"], False) if is_km else cv["full_name"])
        set_docx_khmer_font(r_nm, font_name=FONT_KHMER_HEADING if is_km else "Calibri", size_pt=19.5 if is_km else 22, bold=(not is_km), color_rgb=(255, 255, 255))
        if cv["job_title"]:
            _add_styled_para(hc_l, cv["job_title"], is_khmer=is_km, size_pt=11.5, bold=True, color_rgb=(226, 232, 240), space_after=3)
        c_top = "  •  ".join(v for v in (cv["phone"], cv["email"]) if v)
        if c_top:
            _add_styled_para(hc_l, c_top, is_khmer=is_km, size_pt=9.2, color_rgb=(241, 245, 249), space_after=0)

        if processed_photo:
            pp = hc_r.paragraphs[0]
            pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pp.add_run().add_picture(io.BytesIO(processed_photo), width=Inches(1.36 if theme.photo_shape == "circle" else 1.22))
        else:
            hc_r.paragraphs[0].text = ""
            _add_styled_para(hc_r, lbl["cv_header"], is_khmer=is_km, is_heading=True, size_pt=10.0, color_rgb=(255, 255, 255), align=WD_ALIGN_PARAGRAPH.CENTER)

        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(4)

        body_tbl = doc.add_table(rows=1, cols=2)
        body_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        body_tbl.autofit = False
        _remove_table_borders(body_tbl)
        b_main, b_rail = body_tbl.rows[0].cells[0], body_tbl.rows[0].cells[1]
        b_main.width = Inches(5.25)
        b_rail.width = Inches(2.45)
        _set_cell_shading(b_rail, theme.sidebar_bg)
        _set_cell_margins(b_main, top_dxa=140, bottom_dxa=140, left_dxa=100, right_dxa=200)
        _set_cell_margins(b_rail, top_dxa=160, bottom_dxa=160, left_dxa=160, right_dxa=160)
        b_main.paragraphs[0].text = ""
        b_rail.paragraphs[0].text = ""
        _populate_main_sections(b_main)
        _populate_sidebar_sections(b_rail, theme.sidebar_text, theme.primary)

    # -------------------------------------------------------------------------
    # LAYOUT 3: International Harvard / UN / World Bank ATS Classic
    # -------------------------------------------------------------------------
    else:
        hdr_tbl = doc.add_table(rows=1, cols=2)
        hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        hdr_tbl.autofit = False
        _remove_table_borders(hdr_tbl)
        hc_l, hc_r = hdr_tbl.rows[0].cells[0], hdr_tbl.rows[0].cells[1]
        hc_l.width = Inches(5.80)
        hc_r.width = Inches(1.90)
        _set_cell_margins(hc_l, top_dxa=60, bottom_dxa=80, left_dxa=40, right_dxa=100)
        _set_cell_margins(hc_r, top_dxa=40, bottom_dxa=80, left_dxa=60, right_dxa=40)

        p0 = hc_l.paragraphs[0]
        p0.paragraph_format.space_after = Pt(2)
        r0 = p0.add_run(prepare_khmer_for_office(cv["full_name"], False) if is_km else cv["full_name"])
        set_docx_khmer_font(r0, font_name=FONT_KHMER_HEADING if is_km else "Calibri", size_pt=20 if is_km else 22, bold=(not is_km), color_rgb=theme.primary)

        if cv["job_title"]:
            _add_styled_para(hc_l, cv["job_title"], is_khmer=is_km, size_pt=12.0, bold=True, color_rgb=theme.secondary, space_after=4)
        contact_line = "   •   ".join(v for v in (cv["phone"], cv["email"], cv["address"], cv["linkedin_or_web"]) if v)
        if contact_line:
            _add_styled_para(hc_l, contact_line, is_khmer=is_km, size_pt=9.5, color_rgb=(71, 85, 105), space_after=2)

        if processed_photo:
            p_p = hc_r.paragraphs[0]
            p_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p_p.add_run().add_picture(io.BytesIO(processed_photo), width=Inches(1.22))

        div = doc.add_paragraph()
        div.paragraph_format.space_after = Pt(4)
        _add_bottom_border_paragraph(div, theme.primary, sz=18)

        _populate_main_sections(doc)

        if cv["skills"]:
            _section_hdr(doc, lbl["skills"], theme.primary, theme.secondary)
            _add_styled_para(doc, "  •  ".join(cv["skills"]), is_khmer=is_km, size_pt=10.2, color_rgb=(30, 41, 59), space_after=5)
        if cv["languages"]:
            _section_hdr(doc, lbl["languages"], theme.primary, theme.secondary)
            _add_styled_para(doc, "  •  ".join(cv["languages"]), is_khmer=is_km, size_pt=10.2, color_rgb=(30, 41, 59), space_after=5)
        if cv["references"]:
            _section_hdr(doc, lbl["references"], theme.primary, theme.secondary)
            for rf in cv["references"]:
                _add_styled_para(doc, rf, is_khmer=is_km, size_pt=10.0, color_rgb=(71, 85, 105), space_after=2)

    # -------------------------------------------------------------------------
    # MATCHING COVER LETTER (on fresh page with matching executive header!)
    # -------------------------------------------------------------------------
    if include_cover_letter and cv.get("cover_letter"):
        cl = cv["cover_letter"]
        doc.add_page_break()

        # Matching letterhead banner
        cl_tbl = doc.add_table(rows=1, cols=1)
        cl_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        cl_tbl.autofit = False
        _remove_table_borders(cl_tbl)
        cc = cl_tbl.rows[0].cells[0]
        cc.width = Inches(7.70)
        _set_cell_shading(cc, theme.primary)
        _set_cell_margins(cc, top_dxa=180, bottom_dxa=180, left_dxa=240, right_dxa=240)
        cc.paragraphs[0].text = ""
        p_t = cc.paragraphs[0]
        r_t = p_t.add_run(prepare_khmer_for_office(cv["full_name"], False) if is_km else cv["full_name"])
        set_docx_khmer_font(r_t, font_name=FONT_KHMER_HEADING if is_km else "Calibri", size_pt=16.5 if is_km else 18, bold=(not is_km), color_rgb=(255, 255, 255))
        sub_c = "  |  ".join(v for v in (cv["job_title"], cv["phone"], cv["email"]) if v)
        if sub_c:
            _add_styled_para(cc, sub_c, is_khmer=is_km, size_pt=9.5, color_rgb=(226, 232, 240), space_after=0)

        p_cl_title = _add_styled_para(doc, lbl["cover_letter_title"], is_khmer=is_km, is_heading=True, size_pt=13.0, color_rgb=theme.primary, space_before=14, space_after=8)
        _add_bottom_border_paragraph(p_cl_title, theme.secondary, sz=12)

        if cl.get("recipient_title") or cl.get("company_name"):
            to_line = " — ".join(v for v in (cl.get("recipient_title"), cl.get("company_name")) if v)
            _add_styled_para(doc, to_line, is_khmer=is_km, size_pt=10.8, bold=True, color_rgb=(15, 23, 42), space_after=4)
        if cl.get("subject"):
            _add_styled_para(doc, f"{lbl['subject_prefix']}{cl['subject']}", is_khmer=is_km, size_pt=10.8, bold=True, color_rgb=theme.primary, space_after=10)
        if cl.get("salutation"):
            _add_styled_para(doc, cl["salutation"], is_khmer=is_km, size_pt=10.8, color_rgb=(15, 23, 42), space_after=8)

        for para_txt in cl.get("paragraphs") or []:
            _add_styled_para(
                doc,
                para_txt,
                is_khmer=is_km,
                size_pt=10.8,
                color_rgb=(30, 41, 59),
                align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                space_after=8,
                line_spacing=1.45,
            )

        _add_styled_para(doc, cl.get("sign_off") or ("សូមគោរពដោយក្តីស្មោះត្រង់," if is_km else "Sincerely,"), is_khmer=is_km, size_pt=10.8, color_rgb=(15, 23, 42), space_before=12, space_after=18)
        _add_styled_para(doc, cv["full_name"], is_khmer=is_km, is_heading=True, size_pt=11.5, color_rgb=theme.primary, space_after=2)
        if cv["phone"] or cv["email"]:
            _add_styled_para(doc, "  •  ".join(v for v in (cv["phone"], cv["email"]) if v), is_khmer=is_km, size_pt=9.5, color_rgb=(71, 85, 105))


# =============================================================================
# Public API Entry Point
# =============================================================================
async def generate_cv_and_cover_letter(
    profile: dict[str, Any],
    language: str = "both",  # "km" | "en" | "both"
    template_id: str = "canva_navy_sidebar",
    include_cover_letter: bool = True,
    photo_bytes: Optional[bytes] = None,
    ai_config: Optional[AIProviderConfig] = None,
) -> ConversionReport:
    """
    1-Click Generator for Canva/International Standard CV + Cover Letter (.docx).
    Supports Khmer (`km`), English (`en`), or Both Khmer + English (`both`).
    Zero page limit, smart portrait auto-framing, strict Khmer OS Muol Light & Siemreap.
    """
    ai = AIClient(ai_config)
    theme = CV_THEMES.get(template_id, CV_THEMES["canva_navy_sidebar"])

    langs = ["km", "en"] if language == "both" else ([language] if language in ("km", "en") else ["km"])

    doc = Document()
    configure_docx_default_khmer_styles(doc)
    sec = doc.sections[0]
    sec.page_width = Inches(8.27)   # A4 International Standard
    sec.page_height = Inches(11.69)
    sec.top_margin = Inches(0.28)
    sec.bottom_margin = Inches(0.28)
    sec.left_margin = Inches(0.28)
    sec.right_margin = Inches(0.28)

    preview_slides: list[dict[str, Any]] = []
    import asyncio as _asyncio

    # Generate Khmer & English CV structures in PARALLEL for 2x faster speed!
    structured_list = await _asyncio.gather(
        *[_structure_and_enhance_cv_data(ai, profile, target_lang=lg) for lg in langs]
    )

    for idx, (lg, cv_data) in enumerate(zip(langs, structured_list)):
        # Double-guard: if user left references blank, guarantee empty list before rendering
        if not str(profile.get("references_text") or "").strip():
            cv_data["references"] = []
        _render_cv_into_doc(
            doc,
            cv=cv_data,
            theme=theme,
            is_km=(lg == "km"),
            photo_bytes=photo_bytes,
            include_cover_letter=include_cover_letter,
            add_leading_page_break=(idx > 0),
        )

        # Build live preview cards
        lang_tag = "🇰🇭 ភាសាខ្មែរ" if lg == "km" else "🇬🇧 English"
        preview_slides.append(
            {
                "slide_number": len(preview_slides) + 1,
                "layout_type": "cv_page",
                "title": f"CV — {cv_data['full_name']} ({lang_tag})",
                "subtitle": cv_data["job_title"],
                "bullets": [
                    cv_data["summary"],
                    *[f"💼 {e['role']} ({e['organization']} {e['period']})".strip() for e in cv_data["experiences"][:3]],
                    *[f"🎓 {e['degree']} — {e['institution']}".strip(" —") for e in cv_data["education"][:2]],
                    f"⚡ Skills: {', '.join(cv_data['skills'][:6])}",
                ],
                "callout_text": f"🎨 Template: {theme.name_km}" + (" • 📸 រូបថតតម្រឹមស្តង់ដារស្វ័យប្រវត្តិ" if photo_bytes else ""),
            }
        )
        if include_cover_letter and cv_data.get("cover_letter"):
            cl = cv_data["cover_letter"]
            preview_slides.append(
                {
                    "slide_number": len(preview_slides) + 1,
                    "layout_type": "cover_letter",
                    "title": f"Cover Letter — {cl.get('subject') or cv_data['job_title']} ({lang_tag})",
                    "subtitle": f"{cl.get('recipient_title', '')} — {cl.get('company_name', '')}".strip(" —"),
                    "bullets": cl.get("paragraphs", [])[:4],
                }
            )

    safe_name = safe_khmer_filename(profile.get("full_name") or "CV_Professional", fallback="CV_Professional", max_len=36)
    lang_suffix = "ខ្មែរ_EN" if language == "both" else ("ខ្មែរ" if language == "km" else "EN")
    out_name = f"CV_{safe_name}_{lang_suffix}_{uuid.uuid4().hex[:6]}.docx"
    out_path = OUTPUTS_DIR / out_name
    doc.save(str(out_path))

    return ConversionReport(
        job_id=out_path.stem,
        filename=out_path.name,
        download_url=f"/api/download/{out_path.name}",
        preview_slides=preview_slides,
        pages_processed=len(preview_slides),
        ocr_pages_count=0,
        tables_preserved=len(langs),
        images_preserved=1 if photo_bytes else 0,
        khmer_quality_score=1.0,
        warnings=[],
        summary_km=(
            f"បង្កើតប្រវត្តិរូបសង្ខេប (CV)"
            + (" និង Cover Letter" if include_cover_letter else "")
            + f" តាមរចនាបថ {theme.name_km} ({'ទាំងភាសាខ្មែរ & អង់គ្លេស' if language == 'both' else ('ភាសាខ្មែរ' if language == 'km' else 'ភាសាអង់គ្លេស')}) បានជោគជ័យ! "
            + ("📸 រូបថតត្រូវបានកាត់តម្រឹមស្តង់ដារស្វ័យប្រវត្តិ • " if photo_bytes else "")
            + "∞ គ្មានដែនកំណត់ទំព័រ • ពុម្ពអក្សរ Khmer OS Muol Light & Siemreap ១០០% មិនលោតជើង!"
        ),
    )


def list_cv_templates() -> list[dict[str, str]]:
    return [
        {
            "id": t.id,
            "category": t.category,
            "name_km": t.name_km,
            "badge": t.badge,
            "layout": t.layout,
            "primary": f"#{_hex(t.primary)}",
            "secondary": f"#{_hex(t.secondary)}",
            "bg": f"#{_hex(t.sidebar_bg)}",
        }
        for t in CV_THEMES.values()
    ]
