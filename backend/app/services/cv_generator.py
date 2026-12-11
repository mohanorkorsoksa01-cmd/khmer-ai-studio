"""
Module 6: 1-Click Canva / Novoresume Standard CV & Cover Letter Studio v12.3
============================================================================
Generates publication-grade, zero-tofu, strictly language-pure (.docx) CVs/Resumes
AND Pure English Cover Letters across 42 Modern International & Cambodian Templates:
  - Strict Language Purity:
      * Pure Khmer CV (`km`)     : 100% Khmer (no English headers/labels or mixed text)
      * Pure English CV (`en`)   : 100% English (0 Khmer characters — smart auto-translation/romanization)
      * Both (`both`)            : Clean Pure Khmer CV + Clean Pure English CV + Pure English Cover Letter
      * Cover Letter             : ALWAYS 100% Pure International English (Canva 2-Col or Novoresume Banner)
  - Popular Standard Typography & Left Alignment:
      * English (`Calibri`, `Segoe UI`, `Georgia`, `Arial` — 10pt body, 11.5pt headings, 20-22pt name)
      * Khmer   (`Khmer OS Siemreap` or `Khmer OS Battambang` body + `Khmer OS Muol Light` headings)
      * Strictly LEFT-aligned throughout (zero stretched JUSTIFY gaps!)
      * Crisp Pillow PNG vector icons (phone, email, location, web) & skill bars — ZERO Unicode emojis/tofu!
  - Always includes prominent PROFESSIONAL SUMMARY (`សេចក្តីសង្ខេបវិជ្ជាជីវៈ` / `PROFESSIONAL SUMMARY`).
  - Smart Portrait Auto-Framing (face/skin + foreground auto-centering + transparent RGBA circular/4x6 frame).
"""

from __future__ import annotations

import asyncio
from dataclasses import dataclass
from datetime import datetime
import io
import json
import re
import uuid
from typing import Any, Optional

import httpx
try:
    import numpy as np
except ImportError:
    np = None  # type: ignore
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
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


# Allowed popular fonts
ALLOWED_EN_FONTS = ("Calibri", "Segoe UI", "Georgia", "Arial")
ALLOWED_KM_FONTS = ("Khmer OS Siemreap", "Khmer OS Battambang")

_KHMER_CHAR_RE = re.compile(r"[\u1780-\u17FF]")
_PAREN_EN_DUP_RE = re.compile(r"\s*\([A-Za-z0-9\s/&,.\-]+\)")
_PAREN_KM_DUP_RE = re.compile(r"[\u1780-\u17FF][\u1780-\u17FF\s.,។៖/\-]*\(([^)]+)\)")
_TOFU_GLYPH_RE = re.compile(r"[\uE000-\uF8FF📞✉️📍🌐▸✦▪◆❖★☆■□▫➤➔➢➜●○]")

_UNIVERSAL_TECH_WORDS = {
    "IT", "AI", "SQL", "VBA", "SAP", "HR", "KPI", "OKR", "ATS", "CRM", "ERP",
    "UN", "ADB", "IMF", "NGO", "EU", "US", "UK", "CEO", "CFO", "CTO", "COO",
    "MBA", "MPA", "LLM", "LL.M", "LLB", "LL.B", "PHD", "BA", "MA", "BBA", "B.A",
    "CPA", "ACCA", "CFA", "PMP", "CIA", "IFRS", "CIFRS", "GAAP", "ISO", "FSA",
    "EXCEL", "WORD", "POWERPOINT", "OFFICE", "MICROSOFT", "GOOGLE", "PYTHON",
    "POWERBI", "TABLEAU", "CANVA", "FIGMA", "PHOTOSHOP", "INDESIGN", "ZOOM",
}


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

    # === 3. NOVORESUME / ENHANCV / FLOWCV / ZETY (5) ===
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
    "deloitte_emerald_exec": CVTemplateTheme("deloitte_emerald_exec", "executive", "Deloitte Deep Emerald 2026", "Big 4 Pro", "dual_accent_banner", (6, 78, 59), (16, 185, 129), (240, 253, 244), (15, 23, 42), (236, 253, 245), "circle"),
    "bain_crimson_board": CVTemplateTheme("bain_crimson_board", "executive", "Bain Executive Crimson", "Consulting", "timeline_modern", (153, 27, 27), (30, 41, 59), (254, 242, 242), (24, 24, 27), (254, 242, 242), "rounded_rect"),
    "geneva_navy_timeline": CVTemplateTheme("geneva_navy_timeline", "executive", "Geneva Executive Timeline", "Leadership", "timeline_modern", (12, 36, 74), (202, 138, 4), (241, 245, 249), (15, 23, 42), (239, 246, 255), "circle"),
    "zurich_platinum_exec": CVTemplateTheme("zurich_platinum_exec", "executive", "Zurich Platinum Charcoal", "C-Suite", "dual_accent_banner", (30, 41, 59), (2, 132, 199), (248, 250, 252), (15, 23, 42), (241, 245, 249), "rounded_rect"),

    "canva_tokyo_coral": CVTemplateTheme("canva_tokyo_coral", "canva_modern", "Canva Tokyo Minimal Coral", "Canva 2026", "timeline_modern", (24, 34, 52), (225, 82, 74), (253, 251, 250), (24, 34, 52), (255, 241, 242), "circle"),
    "canva_nordic_fjord": CVTemplateTheme("canva_nordic_fjord", "canva_modern", "Canva Nordic Fjord Blue", "Canva 2026", "dual_accent_banner", (15, 76, 117), (50, 130, 184), (240, 249, 255), (15, 23, 42), (240, 249, 255), "circle"),
    "canva_olive_linen": CVTemplateTheme("canva_olive_linen", "canva_modern", "Canva Olive & Warm Linen", "2026 Trend", "sidebar_left", (54, 83, 20), (180, 115, 42), (247, 250, 242), (28, 25, 23), (247, 250, 242), "circle"),
    "canva_paris_velvet": CVTemplateTheme("canva_paris_velvet", "canva_modern", "Canva Paris Velvet Gold", "Editorial", "split_card", (59, 29, 68), (196, 134, 48), (252, 248, 252), (32, 24, 34), (250, 245, 255), "circle"),

    "resumeio_amsterdam": CVTemplateTheme("resumeio_amsterdam", "novoresume", "Resume.io Amsterdam Modern", "Resume.io", "timeline_modern", (17, 24, 39), (14, 165, 233), (241, 245, 249), (15, 23, 42), (240, 249, 255), "circle"),
    "flowcv_copenhagen": CVTemplateTheme("flowcv_copenhagen", "novoresume", "FlowCV Copenhagen Clean", "FlowCV 2026", "dual_accent_banner", (31, 41, 55), (13, 148, 136), (240, 253, 250), (17, 24, 39), (240, 253, 250), "rounded_rect"),
    "enhancv_singapore_pro": CVTemplateTheme("enhancv_singapore_pro", "novoresume", "Enhancv Singapore Fintech", "Enhancv", "sidebar_right", (10, 61, 58), (217, 119, 6), (240, 253, 244), (15, 23, 42), (236, 253, 245), "circle"),

    "adb_worldbank_pro": CVTemplateTheme("adb_worldbank_pro", "diplomatic_ats", "ADB / IMF Policy Specialist", "Intl Dev", "dual_accent_banner", (0, 62, 116), (0, 145, 179), (240, 249, 255), (15, 23, 42), (239, 246, 255), "rounded_rect"),
    "cambridge_law_fellow": CVTemplateTheme("cambridge_law_fellow", "diplomatic_ats", "Cambridge Law & Legal ATS", "Legal ATS", "timeline_modern", (20, 45, 85), (140, 21, 21), (248, 250, 252), (17, 24, 39), (248, 250, 252), "rounded_rect"),
    "khmer_ministry_prestige": CVTemplateTheme("khmer_ministry_prestige", "diplomatic_ats", "ក្រសួង-ស្ថាប័នជាតិ ២០២៦", "Official KH", "exec_stripe", (18, 52, 102), (196, 142, 24), (248, 250, 252), (15, 23, 42), (239, 246, 255), "rounded_rect"),

    "linear_slate_indigo": CVTemplateTheme("linear_slate_indigo", "creative_tech", "Linear Slate & Indigo 2026", "Tech 2026", "timeline_modern", (30, 27, 75), (79, 70, 229), (238, 242, 255), (15, 23, 42), (238, 242, 255), "circle"),
    "stripe_cobalt_clean": CVTemplateTheme("stripe_cobalt_clean", "creative_tech", "Stripe Cobalt Product Pro", "Product", "dual_accent_banner", (29, 78, 216), (16, 185, 129), (239, 246, 255), (15, 23, 42), (239, 246, 255), "circle"),
    "notion_espresso_minimal": CVTemplateTheme("notion_espresso_minimal", "creative_tech", "Minimal Espresso & Amber", "Minimal 2026", "sidebar_right", (41, 37, 36), (217, 119, 6), (250, 248, 245), (28, 25, 23), (250, 248, 245), "circle"),

    # === 7. v12.4 CANVA ANGLED HERO, NOVORESUME PILL BAR, FRAMED BOX & BENTO CARDS (+12 -> 54 TOTAL!) ===
    "canva_coral_slater": CVTemplateTheme("canva_coral_slater", "canva_modern", "Canva Coral & Charcoal Angled", "Canva Reference", "canva_angled_hero", (78, 84, 92), (242, 168, 152), (240, 241, 243), (28, 32, 38), (253, 242, 240), "circle"),
    "canva_blush_angled": CVTemplateTheme("canva_blush_angled", "canva_modern", "Canva Plum & Rose Angled", "Canva 2026", "canva_angled_hero", (68, 32, 58), (225, 115, 130), (248, 242, 245), (32, 24, 34), (253, 242, 244), "circle"),
    "canva_ocean_angled": CVTemplateTheme("canva_ocean_angled", "canva_modern", "Canva Slate & Aqua Angled", "Canva Pro", "canva_angled_hero", (24, 52, 78), (45, 185, 195), (240, 246, 250), (15, 23, 42), (240, 253, 255), "circle"),

    "novoresume_martin_navy": CVTemplateTheme("novoresume_martin_navy", "novoresume", "Novoresume Navy & Cyan Banner", "Novoresume Ref", "novoresume_pill_bar", (26, 48, 66), (86, 178, 190), (240, 249, 255), (15, 23, 42), (236, 254, 255), "circle"),
    "novoresume_teal_pill": CVTemplateTheme("novoresume_teal_pill", "novoresume", "Novoresume Forest & Gold Bar", "Novoresume", "novoresume_pill_bar", (14, 72, 64), (212, 148, 28), (240, 253, 250), (15, 23, 42), (240, 253, 250), "rounded_rect"),
    "novoresume_slate_pill": CVTemplateTheme("novoresume_slate_pill", "novoresume", "Novoresume Graphite & Sky Bar", "Novoresume Pro", "novoresume_pill_bar", (30, 41, 59), (14, 165, 233), (241, 245, 249), (15, 23, 42), (240, 249, 255), "circle"),

    "paris_monogram_frame": CVTemplateTheme("paris_monogram_frame", "diplomatic_ats", "Paris Framed Executive Gold", "Diplomatic", "minimal_framed_box", (18, 38, 76), (196, 142, 28), (248, 250, 252), (15, 23, 42), (248, 250, 252), "rounded_rect"),
    "geneva_diplomat_frame": CVTemplateTheme("geneva_diplomat_frame", "diplomatic_ats", "Geneva Royal Framed Box", "UN / Treaty", "minimal_framed_box", (12, 58, 122), (13, 122, 134), (244, 248, 255), (15, 23, 42), (240, 247, 255), "rounded_rect"),
    "harvard_boxed_exec": CVTemplateTheme("harvard_boxed_exec", "executive", "Harvard Framed Crimson Exec", "Senior Law", "minimal_framed_box", (124, 24, 42), (30, 41, 59), (255, 250, 250), (24, 24, 27), (254, 242, 242), "rounded_rect"),

    "canva_bento_mint": CVTemplateTheme("canva_bento_mint", "creative_tech", "Canva Bento Emerald Grid", "Bento 2026", "modern_bento_cards", (6, 78, 59), (16, 185, 129), (240, 253, 248), (15, 23, 42), (236, 253, 245), "circle"),
    "pitch_bento_indigo": CVTemplateTheme("pitch_bento_indigo", "creative_tech", "Pitch Bento Electric Indigo", "Tech Bento", "modern_bento_cards", (55, 48, 163), (14, 165, 233), (238, 242, 255), (15, 23, 42), (238, 242, 255), "circle"),
    "studio_bento_amber": CVTemplateTheme("studio_bento_amber", "executive", "Executive Bento Espresso Gold", "Consulting", "modern_bento_cards", (41, 37, 36), (217, 119, 6), (250, 248, 245), (28, 25, 23), (254, 249, 235), "rounded_rect"),
}


def _hex(rgb: tuple[int, int, int]) -> str:
    return f"{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"


def _parse_hex_rgb(val: str) -> Optional[tuple[int, int, int]]:
    s = str(val or "").strip().lstrip("#")
    if len(s) == 6 and re.fullmatch(r"[0-9a-fA-F]{6}", s):
        return (int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))
    return None


def _render_canva_angled_banner_png(
    primary: tuple[int, int, int],
    secondary: tuple[int, int, int],
    w: int = 1540,
    h: int = 210,
) -> bytes:
    """Render Katie Slater style dual-wedge angled Canva top banner at 200 DPI."""
    im = Image.new("RGBA", (w, h), (255, 255, 255, 0))
    d = ImageDraw.Draw(im)
    # Left charcoal/primary wedge rising up on left
    d.polygon([(0, 0), (int(w * 0.72), 0), (int(w * 0.42), h), (0, h)], fill=(*primary, 255))
    # Right soft accent/coral angled band sweeping across top right
    d.polygon([(0, 0), (w, 0), (w, int(h * 0.85))], fill=(*secondary, 245))
    # Subtle intersection darker overlap near left top
    d.polygon([(0, int(h * 0.14)), (int(w * 0.56), int(h * 0.58)), (0, h)], fill=(*primary, 255))
    buf = io.BytesIO()
    im.save(buf, format="PNG")
    return buf.getvalue()


# =============================================================================
# Crisp Pillow Vector PNG Icons & Skill Progress Bars (Zero Unicode Emojis)
# =============================================================================
def _render_contact_icon_png(icon_type: str, color_rgb: tuple[int, int, int]) -> bytes:
    """Render 3x supersampled transparent RGBA PNG contact icons (no tofu squares!)."""
    S = 72
    im = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    col = (*color_rgb, 255)
    lw = 6

    if icon_type == "phone":
        d.rounded_rectangle((20, 10, 52, 62), radius=9, outline=col, width=lw)
        d.line((31, 53, 41, 53), fill=col, width=4)
        d.line((28, 17, 44, 17), fill=col, width=3)
    elif icon_type == "email":
        d.rounded_rectangle((8, 16, 64, 56), radius=7, outline=col, width=lw)
        d.line((10, 19, 36, 40), fill=col, width=lw)
        d.line((62, 19, 36, 40), fill=col, width=lw)
    elif icon_type == "location":
        d.ellipse((18, 10, 54, 46), outline=col, width=lw)
        d.polygon([(20, 34), (52, 34), (36, 63)], fill=col)
        d.ellipse((29, 21, 43, 35), fill=(0, 0, 0, 0))
    else:  # web
        d.ellipse((10, 10, 62, 62), outline=col, width=lw)
        d.ellipse((25, 10, 47, 62), outline=col, width=4)
        d.line((11, 36, 61, 36), fill=col, width=4)

    out = im.resize((24, 24), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    out.save(buf, format="PNG")
    return buf.getvalue()


def _render_skill_bar_png(
    level_pct: int,
    fill_rgb: tuple[int, int, int],
    track_rgb: tuple[int, int, int] = (203, 213, 225),
) -> bytes:
    """Render a sleek Canva-style horizontal rounded progress bar PNG."""
    W, H = 320, 22
    pct = max(35, min(100, int(level_pct)))
    im = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    d.rounded_rectangle((0, 3, W - 1, H - 4), radius=8, fill=(*track_rgb, 255))
    fill_w = max(24, int((W - 2) * (pct / 100.0)))
    d.rounded_rectangle((0, 3, fill_w, H - 4), radius=8, fill=(*fill_rgb, 255))
    buf = io.BytesIO()
    im.save(buf, format="PNG")
    return buf.getvalue()


# =============================================================================
# Smart Studio Portrait Auto-Framing (Skin + Foreground + Transparent RGBA)
# =============================================================================
def process_cv_photo(
    photo_bytes: bytes,
    shape: str = "circle",
    border_rgb: tuple[int, int, int] = (202, 138, 4),
    bg_rgb: tuple[int, int, int] = (255, 255, 255),
) -> bytes:
    """
    Studio-grade smart portrait framing:
      - Auto-orients EXIF rotation
      - Estimates face/subject center via backdrop delta + YCbCr skin-tone mask
      - Crops with clean ~12% headroom above head so portrait is never awkward
      - Renders 3x supersampled transparent RGBA PNG with sleek accent ring
    """
    im = Image.open(io.BytesIO(photo_bytes))
    im = ImageOps.exif_transpose(im).convert("RGB")
    im = ImageEnhance.Brightness(im).enhance(1.03)
    im = ImageEnhance.Contrast(im).enhance(1.06)
    im = ImageEnhance.Sharpness(im).enhance(1.12)

    w, h = im.size
    face_cx = w * 0.5
    head_top_y: Optional[float] = None

    if np is not None:
        arr = np.asarray(im, dtype=np.float32)

        # 1. Backdrop reference color from top corners
        pad_w = max(4, min(20, w // 12))
        pad_h = max(4, min(20, h // 12))
        tl = arr[:pad_h, :pad_w, :].mean(axis=(0, 1))
        tr = arr[:pad_h, w - pad_w :, :].mean(axis=(0, 1))
        bg_est = (tl + tr) * 0.5
        fg_dist = np.linalg.norm(arr - bg_est, axis=2)
        fg_mask = fg_dist > 22.0

        # 2. YCbCr skin-tone mask for face centering
        R, G, B = arr[:, :, 0], arr[:, :, 1], arr[:, :, 2]
        cb = 128.0 - 0.168736 * R - 0.331264 * G + 0.5 * B
        cr = 128.0 + 0.5 * R - 0.418688 * G - 0.081312 * B
        skin_mask = (cb >= 77.0) & (cb <= 127.0) & (cr >= 133.0) & (cr <= 173.0)

        ys_skin, xs_skin = np.where(skin_mask[: int(h * 0.75), :])
        if len(xs_skin) > max(40, int(w * h * 0.008)):
            face_cx = float(np.median(xs_skin))
            head_top_y = float(np.percentile(ys_skin, 3))

        ys_fg, xs_fg = np.where(fg_mask[: int(h * 0.8), :])
        if len(ys_fg) > max(60, int(w * h * 0.015)):
            fg_top = float(np.percentile(ys_fg, 2))
            if head_top_y is None:
                face_cx = float(np.median(xs_fg))
                head_top_y = fg_top
            else:
                # Hair usually starts slightly above skin top
                head_top_y = max(0.0, min(head_top_y, fg_top + (head_top_y - fg_top) * 0.35))

    if shape == "circle":
        side = min(w, h)
        left = int(round(face_cx - side * 0.5))
        left = max(0, min(w - side, left))
        if head_top_y is not None:
            top = int(round(head_top_y - side * 0.12))
        else:
            top = int(round((h - side) * 0.15))
        top = max(0, min(h - side, top))
        cropped = im.crop((left, top, left + side, top + side))

        S = 720
        cropped = cropped.resize((S, S), Image.Resampling.LANCZOS)
        pad = 16
        canvas = Image.new("RGBA", (S + pad * 2, S + pad * 2), (0, 0, 0, 0))
        d = ImageDraw.Draw(canvas)
        # Sleek crisp ring around transparent circle
        d.ellipse((2, 2, S + pad * 2 - 3, S + pad * 2 - 3), fill=(*border_rgb, 255))
        d.ellipse((10, 10, S + pad * 2 - 11, S + pad * 2 - 11), fill=(255, 255, 255, 255))

        mask = Image.new("L", (S, S), 0)
        ImageDraw.Draw(mask).ellipse((4, 4, S - 4, S - 4), fill=255)
        canvas.paste(cropped, (pad, pad), mask)

        out = canvas.resize((360, 360), Image.Resampling.LANCZOS)
        buf = io.BytesIO()
        out.save(buf, format="PNG")
        return buf.getvalue()

    # Rounded rectangle 3:3.8 portrait
    target_ratio = 3.0 / 3.8
    cur_ratio = w / max(h, 1)
    if cur_ratio > target_ratio:
        new_w = int(h * target_ratio)
        left = int(round(face_cx - new_w * 0.5))
        left = max(0, min(w - new_w, left))
        cropped = im.crop((left, 0, left + new_w, h))
    else:
        new_h = int(w / target_ratio)
        if head_top_y is not None:
            top = int(round(head_top_y - new_h * 0.11))
        else:
            top = int(round((h - new_h) * 0.15))
        top = max(0, min(h - new_h, top))
        cropped = im.crop((0, top, w, top + new_h))

    W, H = 540, 680
    cropped = cropped.resize((W, H), Image.Resampling.LANCZOS)
    pad = 12
    canvas = Image.new("RGBA", (W + pad * 2, H + pad * 2), (0, 0, 0, 0))
    d = ImageDraw.Draw(canvas)
    d.rounded_rectangle((2, 2, W + pad * 2 - 3, H + pad * 2 - 3), radius=30, fill=(*border_rgb, 255))
    d.rounded_rectangle((8, 8, W + pad * 2 - 9, H + pad * 2 - 9), radius=24, fill=(255, 255, 255, 255))

    mask = Image.new("L", (W, H), 0)
    ImageDraw.Draw(mask).rounded_rectangle((2, 2, W - 2, H - 2), radius=22, fill=255)
    canvas.paste(cropped, (pad, pad), mask)

    out = canvas.resize((270, 340), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    out.save(buf, format="PNG")
    return buf.getvalue()


# =============================================================================
# OpenXML Table, Border & Pure Font Helpers
# =============================================================================
def _configure_docx_english_defaults(doc: Document, font_name: str = "Calibri") -> None:
    normal = doc.styles["Normal"]
    normal.font.name = font_name
    normal.font.size = Pt(10)
    normal.paragraph_format.line_spacing = 1.18
    normal.paragraph_format.space_after = Pt(4)

    rPr = normal.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), font_name)


def _set_docx_english_font(
    run,
    font_name: str = "Calibri",
    size_pt: float = 10.0,
    bold: bool = False,
    italic: bool = False,
    color_rgb: tuple[int, int, int] = (30, 41, 59),
) -> None:
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = RGBColor(*color_rgb)

    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), font_name)

    half_pt = str(int(round(size_pt * 2)))
    for tag in ("w:sz", "w:szCs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = parse_xml(f'<{tag} {nsdecls("w")} w:val="{half_pt}"/>')
            rPr.append(el)
        else:
            el.set(qn("w:val"), half_pt)

    b = rPr.find(qn("w:b"))
    bCs = rPr.find(qn("w:bCs"))
    if bold:
        if bCs is None:
            el_bcs = parse_xml(f'<w:bCs {nsdecls("w")}/>')
            if b is not None:
                b.addnext(el_bcs)
            else:
                rPr.append(el_bcs)
    elif bCs is not None:
        rPr.remove(bCs)

    lang = rPr.find(qn("w:lang"))
    if lang is None:
        lang = parse_xml(f'<w:lang {nsdecls("w")} w:val="en-US"/>')
        rPr.append(lang)
    else:
        lang.set(qn("w:val"), "en-US")
        if qn("w:bidi") in lang.attrib:
            del lang.attrib[qn("w:bidi")]


def _insert_tcpr_ordered(tcPr, element, order_tags=("tcW", "gridSpan", "tcBorders", "shd", "tcMar", "vAlign")) -> None:
    """Insert tcPr child in strict ECMA-376 CT_TcPr order."""
    tag_name = element.tag.split("}")[-1]
    if tag_name not in order_tags:
        tcPr.append(element)
        return
    after_set = set(order_tags[order_tags.index(tag_name) + 1 :])
    for idx, child in enumerate(list(tcPr)):
        if child.tag.split("}")[-1] in after_set:
            tcPr.insert(idx, element)
            return
    tcPr.append(element)


def _set_cell_shading(cell, rgb: tuple[int, int, int]) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:shd")):
        tcPr.remove(old)
    _insert_tcpr_ordered(tcPr, parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{_hex(rgb)}"/>'))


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
    _insert_tcpr_ordered(tcPr, mar)


def _set_row_min_height(row, height_in: float = 10.4) -> None:
    trPr = row._tr.get_or_add_trPr()
    for old in trPr.findall(qn("w:trHeight")):
        trPr.remove(old)
    dxa = int(round(height_in * 1440))
    trPr.append(parse_xml(f'<w:trHeight {nsdecls("w")} w:val="{dxa}" w:hRule="atLeast"/>'))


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
    for idx, child in enumerate(list(tblPr)):
        if child.tag.split("}")[-1] in ("shd", "tblLayout", "tblCellMar", "tblLook"):
            tblPr.insert(idx, borders)
            return
    tblPr.append(borders)


def _add_bottom_border_paragraph(para, rgb: tuple[int, int, int], sz: int = 12) -> None:
    pPr = para._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="4" w:color="{_hex(rgb)}"/>'
        "</w:pBdr>"
    )
    for idx, child in enumerate(list(pPr)):
        if child.tag.split("}")[-1] in ("spacing", "ind", "jc"):
            pPr.insert(idx, pBdr)
            return
    pPr.append(pBdr)


def _add_dual_accent_rule(doc_or_cell, primary: tuple[int, int, int], secondary: tuple[int, int, int], width_in: float = 7.70, split: float = 0.35) -> None:
    """Thin 2-tone Canva / Novoresume horizontal divider rule."""
    tbl = doc_or_cell.add_table(rows=1, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    _remove_table_borders(tbl)
    c0, c1 = tbl.rows[0].cells[0], tbl.rows[0].cells[1]
    c0.width = Inches(round(width_in * split, 2))
    c1.width = Inches(round(width_in * (1.0 - split), 2))
    _set_cell_shading(c0, primary)
    _set_cell_shading(c1, secondary)
    for c in (c0, c1):
        _set_cell_margins(c, top_dxa=20, bottom_dxa=20, left_dxa=0, right_dxa=0)
        p = c.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        r = p.add_run("")
        r.font.size = Pt(2)


def _clean_no_tofu(text: str) -> str:
    s = _TOFU_GLYPH_RE.sub("", str(text or ""))
    return re.sub(r"\s{2,}", " ", s).strip()


def _polish_khmer_cv_prose(text: str) -> str:
    """Fix awkward machine-translation phrasing into dignified official Cambodian Khmer."""
    s = _clean_no_tofu(text)
    if not s:
        return ""
    repls = (
        ("មតិយោបល់ជឿជាក់លើចិត្តខ្ពស់ក្នុងភាពជា", "អ្នកជំនាញវិជ្ជាជីវៈដែលមានបទពិសោធន៍ខ្ពស់ក្នុងតួនាទីជា"),
        ("វិជ្ជាជីវៈវិជ្ជាជីវៈ", "វិជ្ជាជីវៈ"),
        ("រដ្ឋកម្ពុជា", "ព្រះរាជាណាចក្រកម្ពុជា"),
        ("ក្រុមច្បាប់", "ការិយាល័យមេធាវី"),
        ("កាត់ទោសពាក្យស្នើសុំ", "តាមដាននីតិវិធីចុះបញ្ជីពាក្យស្នើសុំ"),
        ("ឯកសារ និងកាត់ទោស", "រៀបចំឯកសារ និងតាមដាននីតិវិធី"),
        ("សេចក្តីព្រាង ពិនិត្យ និងចរចា", "ព្រាង ពិនិត្យ និងចរចា"),
        ("សាលាដំបូងនៃកម្ពុជា", "សាលាដំបូងនៃព្រះរាជាណាចក្រកម្ពុជា"),
        ("តុលាការកំពូលនៃកម្ពុជា", "តុលាការកំពូលនៃព្រះរាជាណាចក្រកម្ពុជា"),
        ("បរិមាណខ្ពស់នៃកិច្ចសន្យាពាណិជ្ជកម្ម", "កិច្ចសន្យាពាណិជ្ជកម្មជាច្រើន"),
    )
    for bad, good in repls:
        if bad in s:
            s = s.replace(bad, good)
    return re.sub(r"\s{2,}", " ", s).strip()


def _add_styled_para(
    container,
    text: str,
    is_khmer: bool,
    is_heading: bool = False,
    size_pt: float = 10.2,
    bold: bool = False,
    italic: bool = False,
    color_rgb: tuple[int, int, int] = (30, 41, 59),
    align: WD_ALIGN_PARAGRAPH = WD_ALIGN_PARAGRAPH.LEFT,
    space_before: float = 0,
    space_after: float = 3,
    line_spacing: float = 1.24,
    font_en: str = "Calibri",
    font_km: str = FONT_KHMER_BODY,
    bullet: bool = False,
    target_para=None,
):
    p = target_para if target_para is not None else container.add_paragraph()
    # Strictly prohibit JUSTIFY (causes stretched spacing gaps in narrow columns)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT if align == WD_ALIGN_PARAGRAPH.JUSTIFY else align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.32 if is_khmer else min(line_spacing, 1.26)

    clean = _clean_no_tofu(text)
    if bullet and clean:
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.first_line_indent = Inches(-0.12)
        stripped = clean.lstrip("•▪▸✦❖★☆■□▫➤➔➢➜●○-*–—\u200b ")
        if not stripped:
            return p
        clean = f"•  {stripped}"

    if is_khmer:
        # segment_words=False avoids zero-width-space width distortion in Word table columns!
        clean = prepare_khmer_for_office(clean, segment_words=False)
        run = p.add_run(clean)
        set_docx_khmer_font(
            run,
            font_name=FONT_KHMER_HEADING if is_heading else font_km,
            size_pt=size_pt,
            bold=(bold if not is_heading else False),
            italic=italic,
            color_rgb=color_rgb,
        )
    else:
        run = p.add_run(clean)
        _set_docx_english_font(
            run,
            font_name=font_en,
            size_pt=size_pt,
            bold=bold or is_heading,
            italic=italic,
            color_rgb=color_rgb,
        )
    return p


def _add_icon_contact_para(
    container,
    icon_type: str,
    value: str,
    is_khmer: bool,
    color_rgb: tuple[int, int, int],
    icon_rgb: tuple[int, int, int],
    font_en: str = "Calibri",
    font_km: str = FONT_KHMER_BODY,
    size_pt: float = 9.2,
    space_after: float = 3.5,
    target_para=None,
) -> None:
    val = _clean_no_tofu(value)
    if not val:
        return
    p = target_para if target_para is not None else container.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.25 if is_khmer else 1.18

    icon_bytes = _render_contact_icon_png(icon_type, icon_rgb)
    r_ico = p.add_run()
    r_ico.add_picture(io.BytesIO(icon_bytes), width=Inches(0.13))

    r_sp = p.add_run("  ")
    txt = prepare_khmer_for_office(val, False) if is_khmer else val
    r_txt = p.add_run(txt)
    if is_khmer and _KHMER_CHAR_RE.search(txt):
        set_docx_khmer_font(r_sp, font_name=font_km, size_pt=size_pt)
        set_docx_khmer_font(r_txt, font_name=font_km, size_pt=size_pt, color_rgb=color_rgb)
    else:
        _set_docx_english_font(r_sp, font_name=font_en, size_pt=size_pt, color_rgb=color_rgb)
        _set_docx_english_font(r_txt, font_name=font_en, size_pt=size_pt, color_rgb=color_rgb)


# =============================================================================
# Strict Language Purity Engine (Pure Khmer CV & Pure English CV/Cover Letter)
# =============================================================================
_KH_TO_EN_GLOSSARY: list[tuple[str, str]] = [
    ("សាកលវិទ្យាល័យភូមិន្ទនីតិសាស្ត្រ និងវិទ្យាសាស្ត្រសេដ្ឋកិច្ច", "Royal University of Law and Economics"),
    ("សាកលវិទ្យាល័យភូមិន្ទនីតិសាស្ត្រ", "Royal University of Law and Economics"),
    ("សាកលវិទ្យាល័យភូមិន្ទភ្នំពេញ", "Royal University of Phnom Penh"),
    ("សាកលវិទ្យាល័យជាតិគ្រប់គ្រង", "National University of Management"),
    ("សាកលវិទ្យាល័យឈានមុខនៅកម្ពុជា", "Leading University in Cambodia"),
    ("អាជ្ញាធរសេវាហិរញ្ញវត្ថុមិនមែនធនាគារ", "Non-Bank Financial Services Authority"),
    ("អង្គភាពសវនកម្មផ្ទៃក្នុង", "Internal Audit Unit"),
    ("នាយកដ្ឋានសវនកម្មផ្ទៃក្នុង", "Internal Audit Department"),
    ("ក្រសួងសេដ្ឋកិច្ច និងហិរញ្ញវត្ថុ", "Ministry of Economy and Finance"),
    ("នាយកផ្នែកសវនកម្មផ្ទៃក្នុង", "Director of Internal Audit"),
    ("នាយកផ្នែក", "Director of"),
    ("មន្ត្រីសវនកម្មផ្ទៃក្នុងជាន់ខ្ពស់", "Senior Internal Audit Officer"),
    ("មន្ត្រីសវនកម្មជាន់ខ្ពស់", "Senior Audit Officer"),
    ("មន្ត្រីសវនកម្មផ្ទៃក្នុង", "Internal Audit Officer"),
    ("មន្ត្រីសវនកម្ម", "Audit Officer"),
    ("ប្រធានផ្នែកធនធានមនុស្ស", "Human Resources Director"),
    ("បរិញ្ញាបត្រជាន់ខ្ពស់នីតិសាស្ត្រ", "Master of Laws (LL.M)"),
    ("អនុបណ្ឌិតនីតិសាស្ត្រ", "Master of Laws (LL.M)"),
    ("អនុបណ្ឌិត", "Master's Degree in"),
    ("បរិញ្ញាបត្រជាន់ខ្ពស់", "Master's Degree"),
    ("បរិញ្ញាបត្រ", "Bachelor's Degree"),
    ("ដឹកនាំសវនកម្មប្រចាំឆ្នាំ", "Led annual audit engagements"),
    ("ស្ថាប័នជាតិ", "National Institution"),
    ("វិភាគទិន្នន័យ និងរៀបចំរបាយការណ៍សវនកម្ម", "Performed data analysis and prepared audit reports"),
    ("សវនកម្មផ្ទៃក្នុង", "Internal Audit"),
    ("ការវិភាគទិន្នន័យ", "Data Analysis"),
    ("វិភាគទិន្នន័យ", "Data Analysis"),
    ("ការវាយតម្លៃទិន្នន័យ", "Data Evaluation"),
    ("នីតិសាស្ត្រ", "Law"),
    ("សវនកម្ម", "Auditing"),
    ("គណនេយ្យ", "Accounting"),
    ("ហិរញ្ញវត្ថុ", "Finance"),
    ("សេដ្ឋកិច្ច", "Economics"),
    ("គ្រប់គ្រង", "Management"),
    ("អភិបាលកិច្ច", "Governance"),
    ("ភាពជាអ្នកដឹកនាំ", "Leadership"),
    ("អនុលោមភាព", "Compliance"),
    ("រាជធានីភ្នំពេញ", "Phnom Penh"),
    ("ភ្នំពេញ", "Phnom Penh"),
    ("ព្រះរាជាណាចក្រកម្ពុជា", "Kingdom of Cambodia"),
    ("កម្ពុជា", "Cambodia"),
    ("បច្ចុប្បន្ន", "Present"),
    ("ភាសាខ្មែរ", "Khmer"),
    ("ភាសាអង់គ្លេស", "English"),
    ("ភាសាកំណើត", "Native"),
    ("ល្អប្រសើរ", "Fluent"),
    ("ស្ទាត់ជំនាញ", "Fluent"),
    ("ស្ថាប័នជំនាញ", "Professional Institution"),
    ("អ.ស.ហ.", "FSA"),
    ("សាកលវិទ្យាល័យ", "University"),
    ("នាយកដ្ឋាន", "Department"),
    ("ក្រសួង", "Ministry"),
]

_EN_TO_KH_GLOSSARY: list[tuple[str, str]] = [
    ("Royal University of Law and Economics", "សាកលវិទ្យាល័យភូមិន្ទនីតិសាស្ត្រ និងវិទ្យាសាស្ត្រសេដ្ឋកិច្ច"),
    ("Royal University of Phnom Penh", "សាកលវិទ្យាល័យភូមិន្ទភ្នំពេញ"),
    ("National University of Management", "សាកលវិទ្យាល័យជាតិគ្រប់គ្រង"),
    ("Build Bright University", "សាកលវិទ្យាល័យបៀលប្រាយ"),
    ("ACLEDA University of Business", "សាកលវិទ្យាល័យអេស៊ីលីដា"),
    ("Institute of Finance and Accounting", "វិទ្យាស្ថានហិរញ្ញវត្ថុ និងគណនេយ្យ"),
    ("Bar Association of the Kingdom of Cambodia", "គណៈមេធាវីនៃព្រះរាជាណាចក្រកម្ពុជា"),
    ("Ministry of Culture and Fine Arts", "ក្រសួងវប្បធម៌ និងវិចិត្រសិល្បៈ"),
    ("Ministry of Commerce", "ក្រសួងពាណិជ្ជកម្ម"),
    ("Courts of First Instance", "សាលាដំបូង"),
    ("Court of Appeal", "សាលាឧទ្ធរណ៍"),
    ("Supreme Court", "តុលាការកំពូល"),
    ("Kingdom of Cambodia", "ព្រះរាជាណាចក្រកម្ពុជា"),
    ("Leading University in Cambodia", "សាកលវិទ្យាល័យឈានមុខនៅកម្ពុជា"),
    ("Litigation and Dispute Resolution", "វិវាទ និងដំណោះស្រាយវិវាទ"),
    ("Corporate and Commercial Law", "ច្បាប់សាជីវកម្ម និងពាណិជ្ជកម្ម"),
    ("Contract Drafting and Negotiation", "ការព្រាង និងការចរចាកិច្ចសន្យា"),
    ("Intellectual Property Protection", "ការការពារកម្មសិទ្ធិបញ្ញា"),
    ("Regulatory Compliance", "អនុលោមភាពតាមបទប្បញ្ញត្តិ"),
    ("Legal Research", "ការស្រាវជ្រាវផ្នែកច្បាប់"),
    ("Attorney-at-Law", "មេធាវី"),
    ("Lecturer in Law", "សាស្ត្រាចារ្យច្បាប់"),
    ("Court Clerk", "ក្រឡាបញ្ជី"),
    ("Lawyer", "មេធាវី"),
    ("Senior Internal Auditor", "សវនករផ្ទៃក្នុងជាន់ខ្ពស់"),
    ("Internal Audit Officer", "មន្ត្រីសវនកម្មផ្ទៃក្នុង"),
    ("Internal Audit Unit", "អង្គភាពសវនកម្មផ្ទៃក្នុង"),
    ("Senior Specialist", "អ្នកជំនាញជាន់ខ្ពស់"),
    ("Senior Auditor", "សវនករជាន់ខ្ពស់"),
    ("Internal Audit", "សវនកម្មផ្ទៃក្នុង"),
    ("Data Analysis", "ការវិភាគទិន្នន័យ"),
    ("Strategic Management", "ការគ្រប់គ្រងយុទ្ធសាស្ត្រ"),
    ("Professional Fluency", "ល្អប្រសើរ"),
    ("Master of Private Law", "បរិញ្ញាបត្រជាន់ខ្ពស់នីតិឯកជន"),
    ("Bachelor of Laws", "បរិញ្ញាបត្រនីតិសាស្ត្រ"),
    ("Bachelor of Management", "បរិញ្ញាបត្រគ្រប់គ្រង"),
    ("Master's Degree", "បរិញ្ញាបត្រជាន់ខ្ពស់"),
    ("Bachelor's Degree", "បរិញ្ញាបត្រ"),
    ("Phnom Penh", "រាជធានីភ្នំពេញ"),
    ("Cambodia", "កម្ពុជា"),
    ("Present", "បច្ចុប្បន្ន"),
    ("Native", "ភាសាកំណើត"),
    ("Fluent", "ស្ទាត់ជំនាញ"),
    ("University", "សាកលវិទ្យាល័យ"),
    ("Department", "នាយកដ្ឋាន"),
    ("Ministry", "ក្រសួង"),
    ("Director", "ប្រធាននាយកដ្ឋាន"),
    ("Manager", "អ្នកគ្រប់គ្រង"),
    ("Specialist", "អ្នកជំនាញ"),
    ("Officer", "មន្ត្រី"),
    ("Auditing", "សវនកម្ម"),
    ("Accounting", "គណនេយ្យ"),
    ("Finance", "ហិរញ្ញវត្ថុ"),
    ("Economics", "សេដ្ឋកិច្ច"),
    ("Management", "ការគ្រប់គ្រង"),
    ("Compliance", "អនុលោមភាព"),
    ("Governance", "អភិបាលកិច្ច"),
    ("Khmer", "ភាសាខ្មែរ"),
    ("English", "ភាសាអង់គ្លេស"),
]

_KH_ROMAN_CONS = {
    "ក": "k", "ខ": "kh", "គ": "k", "ឃ": "kh", "ង": "ng",
    "ច": "ch", "ឆ": "chh", "ជ": "ch", "ឈ": "chh", "ញ": "nh",
    "ដ": "d", "ឋ": "th", "ឌ": "d", "ឍ": "th", "ណ": "n",
    "ត": "t", "ថ": "th", "ទ": "t", "ធ": "th", "ន": "n",
    "ប": "b", "ផ": "ph", "ព": "p", "ភ": "ph", "ម": "m",
    "យ": "y", "រ": "r", "ល": "l", "វ": "v", "ស": "s",
    "ហ": "h", "ឡ": "l", "អ": "a",
}
_KH_ROMAN_VOWEL = {
    "\u17B6": "a", "\u17B7": "e", "\u17B8": "i", "\u17B9": "oe", "\u17BA": "eu",
    "\u17BB": "o", "\u17BC": "u", "\u17BD": "ua", "\u17BE": "aeu", "\u17BF": "oea",
    "\u17C0": "ie", "\u17C1": "e", "\u17C2": "ae", "\u17C3": "ai", "\u17C4": "ao",
    "\u17C5": "au", "\u17C6": "am", "\u17C7": "ah", "\u17C8": "eh",
}
_KH_DIGITS_MAP = str.maketrans("០១២៣៤៥៦៧៨៩", "0123456789")


def _romanize_khmer_text(text: str) -> str:
    """Deterministic transliteration so zero Khmer characters remain in English CVs/Cover Letters."""
    s = str(text or "").translate(_KH_DIGITS_MAP)
    if not _KHMER_CHAR_RE.search(s):
        return s
    # Replace Khmer punctuation with English equivalents
    s = s.replace("។", ".").replace("៕", ".").replace("៖", ":").replace("«", '"').replace("»", '"').replace("ៗ", "")
    # Common polite words
    for k, v in _KH_TO_EN_GLOSSARY:
        if k in s:
            s = s.replace(k, f" {v} ")

    out_words: list[str] = []
    buf: list[str] = []
    i = 0
    n = len(s)
    while i < n:
        ch = s[i]
        if not ("\u1780" <= ch <= "\u17FF"):
            if buf:
                word = "".join(buf)
                out_words.append(word[0].upper() + word[1:] if len(word) > 1 else word)
                buf.clear()
            out_words.append(ch)
            i += 1
            continue
        if ch in _KH_ROMAN_CONS:
            # Check if end of cluster without explicit vowel -> insert implicit 'o'/'a' only when starting
            c_lat = _KH_ROMAN_CONS[ch]
            buf.append(c_lat)
            # Peek next: if another consonant starts (and no coeng), add 'a'/'o' when single vowel-less
            if i + 1 < n and s[i + 1] in _KH_ROMAN_CONS and len(buf) == 1:
                buf.append("a")
        elif ch == "\u17D2":  # Coeng -> subscript consonant follows without vowel
            if i + 1 < n and s[i + 1] in _KH_ROMAN_CONS:
                buf.append(_KH_ROMAN_CONS[s[i + 1]])
                i += 2
                continue
        elif ch in _KH_ROMAN_VOWEL:
            buf.append(_KH_ROMAN_VOWEL[ch])
        elif ch == "\u17CB":  # bantoc shortens previous vowel
            pass
        elif ch in ("\u17CC", "\u17CD", "\u17CE", "\u17CF", "\u17D0", "\u17C9", "\u17CA"):
            pass
        i += 1

    if buf:
        word = "".join(buf)
        out_words.append(word[0].upper() + word[1:] if len(word) > 1 else word)
    res = "".join(out_words)
    return re.sub(r"\s{2,}", " ", res).strip()


def _strip_khmer_keep_latin(text: str) -> str:
    """If string is dual-formatted like 'មន្ត្រីសវនកម្ម (Senior Auditor)', extract English cleanly."""
    s = str(text or "").strip()
    if not _KHMER_CHAR_RE.search(s):
        return s
    m = _PAREN_KM_DUP_RE.search(s)
    if m and not _KHMER_CHAR_RE.search(m.group(1)):
        # If there are multiple dual items separated by slash or comma
        def _repl(mt: re.Match) -> str:
            inner = mt.group(1).strip()
            return inner if not _KHMER_CHAR_RE.search(inner) else mt.group(0)
        cand = _PAREN_KM_DUP_RE.sub(_repl, s)
        cand = re.sub(r"\s*/\s*", " / ", cand).strip(" /")
        if cand and not _KHMER_CHAR_RE.search(cand):
            return cand
    return s


def _strip_latin_paren_for_khmer(text: str) -> str:
    """If Khmer string has redundant English in parens like 'សវនកម្ម (Audit)', strip parens cleanly."""
    s = str(text or "").strip()
    if not _KHMER_CHAR_RE.search(s):
        return s
    cleaned = _PAREN_EN_DUP_RE.sub("", s)
    return re.sub(r"\s{2,}", " ", cleaned).strip()


async def _free_gtx_translate_batch(texts: list[str], src: str, tgt: str) -> list[str]:
    """Translate short CV phrases using free Google GTX endpoint if network is available."""
    if not texts:
        return []
    sep = "\n|||SPLIT|||\n"
    joined = sep.join(texts)
    try:
        async with httpx.AsyncClient(timeout=12.0) as client:
            resp = await client.get(
                "https://translate.googleapis.com/translate_a/single",
                params={"client": "gtx", "sl": src, "tl": tgt, "dt": "t", "q": joined[:4500]},
            )
            if resp.status_code == 200:
                arr = resp.json()
                if arr and isinstance(arr[0], list):
                    tr = "".join(seg[0] for seg in arr[0] if seg and seg[0])
                    parts = [p.strip() for p in re.split(r"\|\|\|\s*SPLIT\s*\|\|\|", tr)]
                    if len(parts) == len(texts):
                        return parts
    except Exception:
        pass
    return texts


def _needs_en_to_km(s: str) -> bool:
    if not s or "@" in s or "http" in s.lower() or s.strip().startswith("+"):
        return False
    words = re.findall(r"[A-Za-z]{2,}", s)
    non_tech = [w for w in words if w.upper() not in _UNIVERSAL_TECH_WORDS]
    return bool(non_tech)


async def _enforce_cv_language_purity(
    ai: AIClient,
    cv: dict[str, Any],
    target_lang: str,  # "km" | "en"
) -> dict[str, Any]:
    """
    Guarantees 100% pure Khmer on Khmer CV and 100% pure English on English CV/Cover Letter!
    """
    if target_lang == "en":
        # 1. Strip dual-language parens & apply Khmer->English glossary
        def _pre_en(s: str) -> str:
            s2 = _strip_khmer_keep_latin(s).translate(_KH_DIGITS_MAP)
            for k, v in _KH_TO_EN_GLOSSARY:
                if k in s2:
                    s2 = s2.replace(k, f" {v} ")
            return re.sub(r"\s{2,}", " ", s2).strip()

        def _walk_collect(obj: Any, keys_skip=("email", "phone", "linkedin_or_web")):
            dirty: list[str] = []
            if isinstance(obj, dict):
                for k, v in obj.items():
                    if k in keys_skip:
                        continue
                    dirty.extend(_walk_collect(v, keys_skip))
            elif isinstance(obj, list):
                for item in obj:
                    dirty.extend(_walk_collect(item, keys_skip))
            elif isinstance(obj, str) and _KHMER_CHAR_RE.search(obj):
                dirty.append(obj)
            return dirty

        # First pass local cleanup on all strings
        def _apply_fn(obj: Any, fn, keys_skip=("email", "phone", "linkedin_or_web")):
            if isinstance(obj, dict):
                return {k: (v if k in keys_skip else _apply_fn(v, fn, keys_skip)) for k, v in obj.items()}
            if isinstance(obj, list):
                return [_apply_fn(x, fn, keys_skip) for x in obj]
            if isinstance(obj, str):
                return fn(obj)
            return obj

        cv = _apply_fn(cv, _pre_en)

        # Online Google GTX batch translation for any longer Khmer phrases (when network enabled)
        dirty_list = list(dict.fromkeys(_walk_collect(cv)))
        trans_map: dict[str, str] = {}
        if dirty_list and ai.cfg.provider != "smart_local":
            translated = await _free_gtx_translate_batch(dirty_list[:30], src="km", tgt="en")
            for src_s, tr_s in zip(dirty_list[:30], translated):
                if tr_s and not _KHMER_CHAR_RE.search(tr_s):
                    trans_map[src_s] = tr_s

        def _finalize_en(s: str) -> str:
            if s in trans_map:
                return _clean_no_tofu(trans_map[s])
            if _KHMER_CHAR_RE.search(s):
                return _clean_no_tofu(_romanize_khmer_text(s))
            return _clean_no_tofu(s)

        cv = _apply_fn(cv, _finalize_en)
        return _normalize_cv_dict(cv, is_khmer=False)

    # target_lang == "km" -> Pure Khmer CV (zero English chrome or phrases)
    def _pre_km(s: str) -> str:
        s2 = _strip_latin_paren_for_khmer(s)
        for en_w, km_w in _EN_TO_KH_GLOSSARY:
            if re.search(rf"\b{re.escape(en_w)}\b", s2, re.IGNORECASE):
                s2 = re.sub(rf"\b{re.escape(en_w)}\b", km_w, s2, flags=re.IGNORECASE)
        return re.sub(r"\s{2,}", " ", s2).strip()

    def _apply_km(obj: Any, fn, keys_skip=("email", "phone", "linkedin_or_web", "cover_letter")):
        if isinstance(obj, dict):
            return {k: (v if k in keys_skip else _apply_km(v, fn, keys_skip)) for k, v in obj.items()}
        if isinstance(obj, list):
            return [_apply_km(x, fn, keys_skip) for x in obj]
        if isinstance(obj, str):
            return fn(obj)
        return obj

    cv = _apply_km(cv, _pre_km)

    # Check if any CV field (besides full_name / cover_letter / email / phone) still has English prose
    def _collect_en(obj: Any, keys_skip=("full_name", "email", "phone", "linkedin_or_web", "cover_letter")):
        items: list[str] = []
        if isinstance(obj, dict):
            for k, v in obj.items():
                if k in keys_skip:
                    continue
                items.extend(_collect_en(v, keys_skip))
        elif isinstance(obj, list):
            for x in obj:
                items.extend(_collect_en(x, keys_skip))
        elif isinstance(obj, str) and _needs_en_to_km(obj):
            items.append(obj)
        return items

    dirty_en = list(dict.fromkeys(_collect_en(cv)))
    tr_km_map: dict[str, str] = {}
    if dirty_en and ai.cfg.provider != "smart_local":
        translated = await _free_gtx_translate_batch(dirty_en[:30], src="en", tgt="km")
        for src_s, tr_s in zip(dirty_en[:30], translated):
            if tr_s and _KHMER_CHAR_RE.search(tr_s):
                tr_km_map[src_s] = tr_s

    def _finalize_km(s: str) -> str:
        res = tr_km_map.get(s, s)
        return _polish_khmer_cv_prose(res)

    cv = _apply_km(cv, _finalize_km)
    return _normalize_cv_dict(cv, is_khmer=True)


_SKIP_SECTION_HEADERS = {
    "professional experience", "work experience", "experience", "employment history",
    "career history", "education", "academic background", "qualifications",
    "certifications", "certifications & training", "skills", "core competencies",
    "បទពិសោធន៍ការងារ", "បទពិសោធន៍វិជ្ជាជីវៈ", "ប្រវត្តិការសិក្សា", "ការអប់រំ", "ជំនាញឯកទេស",
}
_BULLET_START_RE = re.compile(r"^[\uE000-\uF8FF•▪▸✦❖★☆■□▫➤➔➢➜●○\-–—*]+\s*")
_DATE_OR_PERIOD_RE = re.compile(r"(?:19|20)\d{2}|present|បច្ចុប្បន្ន|since\s+\d{4}", re.IGNORECASE)


def _infer_role_accurate_skills(role: str, context_text: str, is_km: bool) -> list[str]:
    """Infer accurate, role-appropriate domain skills when skills_text was left blank (NEVER fake audit/data skills!)."""
    blob = f"{role}\n{context_text}".lower()
    if any(k in blob for k in ("lawyer", "attorney", "legal", "law", "litigation", "court", "មេធាវី", "ច្បាប់", "តុលាការ", "នីតិ")):
        return (
            ["វិវាទ និងដំណោះស្រាយវិវាទ", "ច្បាប់សាជីវកម្ម និងពាណិជ្ជកម្ម", "ការព្រាង និងការចរចាកិច្ចសន្យា", "ការការពារកម្មសិទ្ធិបញ្ញា", "អនុលោមភាព និងការប្រឹក្សាច្បាប់"]
            if is_km
            else ["Litigation & Dispute Resolution", "Corporate & Commercial Law", "Contract Drafting & Negotiation", "Intellectual Property Protection", "Regulatory Compliance & Advisory"]
        )
    if any(k in blob for k in ("lecturer", "professor", "teacher", "instructor", "faculty", "សាស្ត្រាចារ្យ", "គ្រូបង្រៀន", "បង្រៀន")):
        return (
            ["ការបង្រៀន និងអភិវឌ្ឍកម្មវិធីសិក្សា", "ការស្រាវជ្រាវ និងវិភាគឯកសារ", "ការវាយតម្លៃសមត្ថភាពនិស្សិត", "ការណែនាំ និងបណ្តុះបណ្តាល", "ជំនាញបទបង្ហាញ និងទំនាក់ទំនង"]
            if is_km
            else ["Curriculum Design & Teaching", "Academic Research & Writing", "Student Assessment & Mentoring", "Executive Presentation Skills", "Higher Education Instruction"]
        )
    if any(k in blob for k in ("audit", "account", "finance", "tax", "សវនកម្ម", "គណនេយ្យ", "ហិរញ្ញវត្ថុ")):
        return (
            ["សវនកម្មផ្ទៃក្នុង និងអនុលោមភាព", "គណនេយ្យ និងរបាយការណ៍ហិរញ្ញវត្ថុ", "ការវាយតម្លៃហានិភ័យ", "ការវិភាគទិន្នន័យហិរញ្ញវត្ថុ", "ស្តង់ដារគណនេយ្យអន្តរជាតិ (IFRS)"]
            if is_km
            else ["Internal Audit & Compliance", "Financial Reporting & IFRS", "Risk Assessment & Governance", "Financial Data Analysis", "Internal Controls"]
        )
    return (
        ["ការគ្រប់គ្រង និងសម្របសម្រួលការងារ", "ការរៀបចំផែនការយុទ្ធសាស្ត្រ", "ទំនាក់ទំនងវិជ្ជាជីវៈ និងការចរចា", "ការដោះស្រាយបញ្ហា និងការវិភាគ", "ការគ្រប់គ្រងឯកសារការិយាល័យ"]
        if is_km
        else ["Operations & Project Management", "Strategic Planning", "Stakeholder Communication", "Analytical Problem Solving", "Microsoft Office Suite"]
    )


def _parse_freeform_experience_entries(raw_text: str) -> list[dict[str, Any]]:
    """Parse both pipe-delimited ('Role | Org | Date | Detail') and real multi-line Word CV blocks."""
    lines = [ln.strip() for ln in (raw_text or "").splitlines() if ln.strip()]
    entries: list[dict[str, Any]] = []
    cur: Optional[dict[str, Any]] = None

    for raw_ln in lines:
        cleaned = _clean_no_tofu(_BULLET_START_RE.sub("", raw_ln))
        if not cleaned or cleaned.lower().rstrip(":៖") in _SKIP_SECTION_HEADERS:
            continue

        has_bullet = bool(_BULLET_START_RE.match(raw_ln))
        if "|" in raw_ln and not has_bullet:
            parts = [_clean_no_tofu(p) for p in raw_ln.split("|")]
            entries.append(
                {
                    "role": parts[0],
                    "organization": parts[1] if len(parts) > 1 else "",
                    "period": parts[2] if len(parts) > 2 else "",
                    "bullets": [parts[3]] if len(parts) > 3 and parts[3] else [],
                }
            )
            cur = entries[-1]
            continue

        if has_bullet:
            if cur is None:
                cur = {"role": "Professional Experience", "organization": "", "period": "", "bullets": []}
                entries.append(cur)
            if cleaned not in cur["bullets"]:
                cur["bullets"].append(cleaned)
            continue

        # Header or organization sub-line without pipes
        looks_like_date_role = bool(_DATE_OR_PERIOD_RE.search(cleaned)) and len(cleaned) <= 130
        if looks_like_date_role:
            # Split 'Role — Period' or 'Role, Org (Period)' cleanly if separated by tabs/multi-spaces
            role_part, org_part, per_part = cleaned, "", ""
            m_per = re.search(
                r"((?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:tember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)?\s*(?:19|20)\d{2}\s*[–\-–to]+\s*(?:Present|បច្ចុប្បន្ន|(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)?[a-z]*\s*(?:19|20)\d{2}))",
                cleaned,
                re.IGNORECASE,
            )
            if m_per:
                per_part = m_per.group(1).strip(" ,;-–")
                role_part = (cleaned[: m_per.start()] + " " + cleaned[m_per.end() :]).strip(" ,;|\t-–")
            cur = {"role": role_part or cleaned, "organization": org_part, "period": per_part, "bullets": []}
            entries.append(cur)
        elif cur is not None and not cur["organization"] and not cur["bullets"] and len(cleaned) <= 95:
            cur["organization"] = cleaned
        elif cur is not None and len(cleaned) > 70:
            if cleaned not in cur["bullets"]:
                cur["bullets"].append(cleaned)
        else:
            cur = {"role": cleaned, "organization": "", "period": "", "bullets": []}
            entries.append(cur)

    return entries


def _parse_freeform_education_entries(raw_text: str) -> list[dict[str, str]]:
    """Parse both pipe-delimited and real multi-line Education entries."""
    lines = [ln.strip() for ln in (raw_text or "").splitlines() if ln.strip()]
    entries: list[dict[str, str]] = []
    cur: Optional[dict[str, str]] = None

    for raw_ln in lines:
        cleaned = _clean_no_tofu(_BULLET_START_RE.sub("", raw_ln))
        if not cleaned or cleaned.lower().rstrip(":៖") in _SKIP_SECTION_HEADERS:
            continue
        if "|" in raw_ln:
            parts = [_clean_no_tofu(p) for p in raw_ln.split("|")]
            entries.append(
                {
                    "degree": parts[0],
                    "institution": parts[1] if len(parts) > 1 else "",
                    "period": parts[2] if len(parts) > 2 else "",
                    "details": parts[3] if len(parts) > 3 else "",
                }
            )
            cur = entries[-1]
            continue

        m_yr = re.search(r"((?:19|20)\d{2}(?:\s*[–\-]\s*(?:Present|(?:19|20)\d{2}))?)", cleaned)
        if m_yr or cur is None or cur["institution"]:
            per = m_yr.group(1) if m_yr else ""
            deg = (cleaned[: m_yr.start()] + " " + cleaned[m_yr.end() :]).strip(" ,;-–") if m_yr else cleaned
            cur = {"degree": deg or cleaned, "institution": "", "period": per, "details": ""}
            entries.append(cur)
        else:
            cur["institution"] = cleaned

    return entries


# =============================================================================
# AI Executive Enhancer & Structured Builder
# =============================================================================
async def _structure_and_enhance_cv_data(
    ai: AIClient,
    raw_profile: dict[str, Any],
    target_lang: str,  # "km" | "en"
) -> dict[str, Any]:
    lang_label = (
        "100% PURE Formal Cambodian Khmer ONLY (Chuon Nath standard — ZERO English words or translations in parentheses)"
        if target_lang == "km"
        else "100% PURE International Executive English ONLY (UN / Canva / Novoresume ATS standard — ZERO Khmer characters)"
    )

    if ai.has_live_ai():
        sys_p = (
            f"You are an Elite Executive Resume & Cover Letter Writer.\n"
            f"Write strictly in {lang_label}.\n"
            "STRICT RULES:\n"
            "1. Keep ALL real user facts (names, dates, emails, phones, employers, degrees) accurately — NEVER invent fake jobs/degrees.\n"
            "2. NEVER mix languages: ZERO English words/parens in Khmer CV; ZERO Khmer characters anywhere in English CV (translate/romanize Khmer names & orgs cleanly into English!).\n"
            "3. ALWAYS write a compelling 3-sentence 'summary' (PROFESSIONAL SUMMARY) tailored to the candidate's target role.\n"
            "4. Polish responsibilities into crisp, action-oriented executive bullets.\n"
            "5. If target_lang is 'en', write a polished 3-4 paragraph Cover Letter in 100% International English (Canva/Novoresume style, respectful & persuasive).\n"
            "6. CRITICAL: If 'references_text' in Applicant Input is empty, return \"references\": [] (EMPTY ARRAY — NEVER add 'Available upon request').\n"
            "7. Return STRICT JSON ONLY matching the requested schema."
        )
        schema_hint = {
            "full_name": "Full Name",
            "job_title": "Target or Current Title",
            "email": "email",
            "phone": "phone",
            "address": "city, country",
            "linkedin_or_web": "optional",
            "summary": "3-sentence Professional Summary",
            "experiences": [
                {"role": "Title", "organization": "Org", "period": "2022 - Present", "bullets": ["Impact 1", "Impact 2"]}
            ],
            "education": [
                {"degree": "Degree", "institution": "University", "period": "2018 - 2022", "details": "Honors/Major"}
            ],
            "skills": ["Skill 1", "Skill 2", "Skill 3", "Skill 4"],
            "languages": ["Khmer — Native", "English — Fluent"],
            "certifications": ["Cert 1"],
            "references": [],
            "cover_letter": {
                "recipient_name": "Hiring Manager",
                "recipient_title": "Human Resources Director",
                "company_name": "Target Organization",
                "company_address": "",
                "subject": "Application for ...",
                "salutation": "Dear Hiring Manager,",
                "paragraphs": ["Opening...", "Qualifications...", "Alignment...", "Closing..."],
                "sign_off": "Sincerely,",
            },
        }
        user_p = (
            f"Applicant Input:\n{json.dumps(raw_profile, ensure_ascii=False)}\n\n"
            f"Return STRICT JSON in {lang_label}:\n"
            f"{json.dumps(schema_hint, ensure_ascii=False)}"
        )
        raw = await ai.generate_text(user_p, system_prompt=sys_p, expect_json=True, timeout_sec=48.0)
        if raw:
            parsed = _extract_json(raw)
            if not (parsed and isinstance(parsed, dict) and parsed.get("full_name")):
                # 1 focused retry when primary JSON parsing fails on long input
                raw_retry = await ai.generate_text(user_p, system_prompt=sys_p, expect_json=True, timeout_sec=48.0)
                if raw_retry:
                    parsed = _extract_json(raw_retry)
            if parsed and isinstance(parsed, dict) and parsed.get("full_name"):
                if not str(raw_profile.get("references_text") or "").strip():
                    parsed["references"] = []
                norm = _normalize_cv_dict(parsed, is_khmer=(target_lang == "km"))
                return await _enforce_cv_language_purity(ai, norm, target_lang)

    fb = _fallback_structure_cv(raw_profile, target_lang)
    return await _enforce_cv_language_purity(ai, fb, target_lang)


async def _translate_structured_cv_json(
    ai: AIClient,
    source_cv: dict[str, Any],
    target_lang: str,
    role_hint: str = "",
) -> dict[str, Any]:
    """Derive secondary-language CV (1-to-1 structure alignment) from already-structured primary CV."""
    lang_label = (
        "100% PURE Formal Cambodian Khmer ONLY (Chuon Nath standard — ZERO English words/parens; keep cover_letter in Pure English)"
        if target_lang == "km"
        else "100% PURE International Executive English ONLY (ZERO Khmer characters anywhere)"
    )
    if ai.has_live_ai():
        sys_p = (
            f"You are an Elite Bilingual Executive Resume Translator.\n"
            f"Translate the JSON CV object 1-to-1 into {lang_label} WITHOUT omitting or inventing any job, bullet, degree, or date.\n"
            "Keep email, phone, and references (if empty keep []) untouched. Return STRICT JSON ONLY matching the input schema."
        )
        raw = await ai.generate_text(
            f"Translate 1-to-1 into {lang_label}:\n{json.dumps(source_cv, ensure_ascii=False)}",
            system_prompt=sys_p,
            expect_json=True,
            timeout_sec=48.0,
        )
        if raw:
            parsed = _extract_json(raw)
            if parsed and isinstance(parsed, dict) and parsed.get("full_name"):
                if not source_cv.get("references"):
                    parsed["references"] = []
                norm = _normalize_cv_dict(parsed, is_khmer=(target_lang == "km"))
                return await _enforce_cv_language_purity(ai, norm, target_lang)

    cloned = json.loads(json.dumps(source_cv, ensure_ascii=False))
    if target_lang == "km":
        # Replace pure-English summary cleanly if offline without live translation so Khmer CV has natural Chuon Nath summary
        purified = await _enforce_cv_language_purity(ai, cloned, "km")
        km_role = purified.get("job_title") or role_hint or "អ្នកជំនាញវិជ្ជាជីវៈ"
        km_skills = purified.get("skills") or _infer_role_accurate_skills(km_role, "", is_km=True)
        if _needs_en_to_km(purified.get("summary", "")):
            purified["summary"] = (
                f"អ្នកជំនាញវិជ្ជាជីវៈផ្នែក{km_role} ដែលមានបទពិសោធន៍ទូលំទូលាយក្នុងវិស័យ {', '.join(km_skills[:3])} "
                "ប្រកបដោយសមត្ថភាពខ្ពស់ ក្រមសីលធម៌វិជ្ជាជីវៈ និងការប្តេជ្ញាចិត្តក្នុងការផ្តល់ដំណោះស្រាយប្រកបដោយគុណភាព និងប្រសិទ្ធភាព។"
            )
        return _normalize_cv_dict(purified, is_khmer=True)
    return await _enforce_cv_language_purity(ai, cloned, "en")


def _normalize_cv_dict(d: dict[str, Any], is_khmer: bool) -> dict[str, Any]:
    def _clean(val: Any) -> str:
        s = _clean_no_tofu(str(val or ""))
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
            "recipient_name": _clean(cl.get("recipient_name")),
            "recipient_title": _clean(cl.get("recipient_title")),
            "company_name": _clean(cl.get("company_name")),
            "company_address": _clean(cl.get("company_address")),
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
    role = (raw.get("target_role") or raw.get("job_title") or ("មន្ត្រីជំនាញ" if is_km else "Senior Specialist")).strip()
    org = (raw.get("target_organization") or ("ស្ថាប័នគោលដៅ" if is_km else "Target Organization")).strip()
    rec_name = (raw.get("recipient_name") or "").strip()

    experiences = _parse_freeform_experience_entries(raw.get("experience_text", ""))
    if not experiences:
        experiences.append(
            {
                "role": role,
                "organization": "ស្ថាប័នជំនាញ" if is_km else "Professional Institution",
                "period": "2022 – បច្ចុប្បន្ន" if is_km else "2022 – Present",
                "bullets": [
                    "គ្រប់គ្រង និងអនុវត្តការងារជំនាញប្រកបដោយគុណភាព និងក្រមសីលធម៌វិជ្ជាជីវៈខ្ពស់។"
                    if is_km
                    else "Delivered core professional responsibilities, advisory reporting, and stakeholder coordination."
                ],
            }
        )

    education = _parse_freeform_education_entries(raw.get("education_text", ""))
    if not education:
        education.append(
            {
                "degree": "បរិញ្ញាបត្រជាន់ខ្ពស់ / បរិញ្ញាបត្រ" if is_km else "Bachelor's / Master's Degree",
                "institution": "សាកលវិទ្យាល័យឈានមុខនៅកម្ពុជា" if is_km else "Leading University in Cambodia",
                "period": "2018 – 2022",
                "details": "",
            }
        )

    skills = [
        _clean_no_tofu(s)
        for s in (raw.get("skills_text") or "").replace("\n", ",").split(",")
        if _clean_no_tofu(s)
    ] or _infer_role_accurate_skills(role, raw.get("experience_text", ""), is_km=is_km)

    languages = [
        _clean_no_tofu(s)
        for s in (raw.get("languages_text") or "").replace("\n", ",").split(",")
        if _clean_no_tofu(s)
    ] or (["ភាសាខ្មែរ — ភាសាកំណើត", "ភាសាអង់គ្លេស — ល្អប្រសើរ"] if is_km else ["Khmer — Native", "English — Fluent"])
    certs = [_clean_no_tofu(x) for x in _parse_lines_list(raw.get("certifications_text", "")) if _clean_no_tofu(x)]
    refs = [_clean_no_tofu(x) for x in _parse_lines_list(raw.get("references_text", "")) if _clean_no_tofu(x)]

    summary = (raw.get("summary_text") or "").strip() or (
        f"អ្នកជំនាញវិជ្ជាជីវៈផ្នែក{role} ដែលមានបទពិសោធន៍ទូលំទូលាយក្នុងវិស័យ {', '.join(skills[:3])} "
        "ប្រកបដោយសមត្ថភាពខ្ពស់ ក្រមសីលធម៌វិជ្ជាជីវៈ និងការប្តេជ្ញាចិត្តក្នុងការផ្តល់ប្រឹក្សា និងដំណោះស្រាយប្រកបដោយគុណភាព និងប្រសិទ្ធភាព។"
        if is_km
        else f"Accomplished {role} with proven expertise in {', '.join(skills[:3])}, delivering rigorous advisory support, strategic execution, and high-impact outcomes."
    )

    # Cover Letter data in Pure English ALWAYS (translated/purified in _enforce_cv_language_purity)
    salutation_target = rec_name if rec_name else "Hiring Manager"
    cl = {
        "recipient_name": rec_name or "Hiring Manager",
        "recipient_title": "Human Resources Department",
        "company_name": org,
        "company_address": "",
        "subject": f"Application for the Position of {role}",
        "salutation": f"Dear {salutation_target},",
        "paragraphs": [
            f"I am writing to express my strong interest in the {role} position at {org}. With a dedicated background combining strategic execution and strong technical expertise, I am eager to bring measurable value to your organization.",
            f"Throughout my professional experience, I have developed deep capabilities in {', '.join(skills[:3])}, consistently delivering high-accuracy reporting, rigorous compliance analysis, and collaborative problem-solving across teams.",
            f"I am particularly drawn to {org}'s commitment to excellence and institutional integrity, and I am confident that my skills and work ethic will support your strategic objectives effectively.",
            f"Thank you very much for considering my application. Please find my Curriculum Vitae enclosed for your review, and I welcome the opportunity to discuss how my background aligns with your team's goals.",
        ],
        "sign_off": "Sincerely,",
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
# Pure Language Labels (ZERO Mixing!)
# =============================================================================
def _labels_for_lang(is_km: bool) -> dict[str, str]:
    if is_km:
        return {
            "cv_header": "ប្រវត្តិរូបសង្ខេប",
            "contact": "ព័ត៌មានទំនាក់ទំនង",
            "summary": "សេចក្តីសង្ខេបវិជ្ជាជីវៈ",
            "experience": "បទពិសោធន៍ការងារ",
            "education": "កម្រិតវប្បធម៌ និងការសិក្សា",
            "skills": "ជំនាញឯកទេស",
            "languages": "ភាសា",
            "certifications": "វិញ្ញាបនបត្រ និងវគ្គបណ្តុះបណ្តាល",
            "references": "អ្នកធានា",
        }
    return {
        "cv_header": "CURRICULUM VITAE",
        "contact": "CONTACT",
        "summary": "PROFESSIONAL SUMMARY",
        "experience": "WORK EXPERIENCE",
        "education": "EDUCATION",
        "skills": "SKILLS",
        "languages": "LANGUAGES",
        "certifications": "CERTIFICATIONS & TRAINING",
        "references": "REFERENCES",
    }


def _photo_canvas_bg(theme: CVTemplateTheme) -> tuple[tuple[int, int, int], tuple[int, int, int]]:
    if theme.layout in ("sidebar_left", "sidebar_right"):
        return theme.sidebar_bg, theme.secondary
    if theme.layout == "banner_2col":
        return theme.primary, theme.secondary
    if theme.layout == "dual_accent_banner":
        return theme.secondary, (255, 255, 255)
    if theme.layout in ("split_card", "timeline_modern"):
        return theme.accent_soft, theme.primary
    return (255, 255, 255), theme.secondary


# =============================================================================
# Canva / International Word (.docx) CV Renderer
# =============================================================================
def _render_cv_into_doc(
    doc: Document,
    cv: dict[str, Any],
    theme: CVTemplateTheme,
    is_km: bool,
    photo_bytes: Optional[bytes],
    add_leading_page_break: bool = False,
    font_en: str = "Calibri",
    font_km: str = FONT_KHMER_BODY,
) -> Optional[bytes]:
    if add_leading_page_break:
        doc.add_page_break()

    lbl = _labels_for_lang(is_km)
    bg_for_photo, ring_rgb = _photo_canvas_bg(theme)

    processed_photo: Optional[bytes] = None
    if photo_bytes:
        try:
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
            size_pt=11.0 if is_km else 11.2,
            bold=True,
            color_rgb=color,
            space_before=7,
            space_after=4,
            font_en=font_en,
            font_km=font_km,
        )
        if border_col:
            _add_bottom_border_paragraph(p, border_col, sz=10)
        return p

    def _populate_main_sections(cell):
        # PROFESSIONAL SUMMARY — always prominently displayed!
        if cv["summary"]:
            _section_hdr(cell, lbl["summary"], theme.primary, theme.secondary)
            _add_styled_para(
                cell,
                cv["summary"],
                is_khmer=is_km,
                size_pt=10.0,
                color_rgb=(30, 41, 59),
                align=WD_ALIGN_PARAGRAPH.LEFT,
                space_after=6,
                line_spacing=1.22,
                font_en=font_en,
                font_km=font_km,
            )

        # WORK EXPERIENCE
        if cv["experiences"]:
            _section_hdr(cell, lbl["experience"], theme.primary, theme.secondary)
            for exp in cv["experiences"]:
                role_line = exp["role"]
                if exp.get("period"):
                    role_line += f"  |  {exp['period']}"
                _add_styled_para(cell, role_line, is_khmer=is_km, size_pt=10.6, bold=True, color_rgb=theme.primary, space_before=4, space_after=1, font_en=font_en, font_km=font_km)
                if exp.get("organization"):
                    _add_styled_para(cell, exp["organization"], is_khmer=is_km, size_pt=9.6, italic=True, color_rgb=theme.secondary, space_after=2, font_en=font_en, font_km=font_km)
                for b in exp.get("bullets") or []:
                    _add_styled_para(cell, b, is_khmer=is_km, size_pt=9.8, color_rgb=(30, 41, 59), space_after=2, line_spacing=1.22, font_en=font_en, font_km=font_km, bullet=True)

        # EDUCATION
        if cv["education"]:
            _section_hdr(cell, lbl["education"], theme.primary, theme.secondary)
            for edu in cv["education"]:
                deg = edu["degree"] + (f"  |  {edu['period']}" if edu.get("period") else "")
                _add_styled_para(cell, deg, is_khmer=is_km, size_pt=10.4, bold=True, color_rgb=theme.primary, space_before=4, space_after=1, font_en=font_en, font_km=font_km)
                inst = edu.get("institution", "")
                if edu.get("details"):
                    inst = f"{inst} — {edu['details']}" if inst else edu["details"]
                if inst:
                    _add_styled_para(cell, inst, is_khmer=is_km, size_pt=9.6, color_rgb=(71, 85, 105), space_after=3, font_en=font_en, font_km=font_km)

        # CERTIFICATIONS
        if cv["certifications"]:
            _section_hdr(cell, lbl["certifications"], theme.primary, theme.secondary)
            for c in cv["certifications"]:
                _add_styled_para(cell, c, is_khmer=is_km, size_pt=9.8, color_rgb=(30, 41, 59), space_after=2, font_en=font_en, font_km=font_km, bullet=True)

    def _populate_sidebar_sections(cell, txt_color: tuple[int, int, int], hdr_color: tuple[int, int, int]):
        _section_hdr(cell, lbl["contact"], hdr_color, theme.secondary)
        is_dark_sb = (theme.sidebar_bg[0] + theme.sidebar_bg[1] + theme.sidebar_bg[2]) < 360
        icon_rgb = (248, 250, 252) if (is_dark_sb and txt_color[0] > 180) else theme.secondary
        for itype, val in (("phone", cv["phone"]), ("email", cv["email"]), ("location", cv["address"]), ("web", cv["linkedin_or_web"])):
            if val:
                _add_icon_contact_para(cell, itype, val, is_khmer=is_km, color_rgb=txt_color, icon_rgb=icon_rgb, font_en=font_en, font_km=font_km)

        if cv["skills"]:
            _section_hdr(cell, lbl["skills"], hdr_color, theme.secondary)
            for idx_sk, sk in enumerate(cv["skills"]):
                _add_styled_para(cell, sk, is_khmer=is_km, size_pt=9.4, color_rgb=txt_color, space_after=2.5, font_en=font_en, font_km=font_km, bullet=True)
                # Sleek skill bar under top 4 skills on Canva sidebar
                if idx_sk < 4:
                    pct = [92, 86, 80, 75][idx_sk]
                    track = (71, 85, 105) if is_dark_sb else (203, 213, 225)
                    bar_png = _render_skill_bar_png(pct, theme.secondary, track)
                    pb = cell.add_paragraph()
                    pb.paragraph_format.space_before = Pt(0)
                    pb.paragraph_format.space_after = Pt(4)
                    pb.paragraph_format.line_spacing = 1.0
                    pb.add_run().add_picture(io.BytesIO(bar_png), width=Inches(1.85))

        if cv["languages"]:
            _section_hdr(cell, lbl["languages"], hdr_color, theme.secondary)
            for lg in cv["languages"]:
                _add_styled_para(cell, lg, is_khmer=is_km, size_pt=9.4, color_rgb=txt_color, space_after=2.5, font_en=font_en, font_km=font_km, bullet=True)

        if cv["references"]:
            _section_hdr(cell, lbl["references"], hdr_color, theme.secondary)
            for rf in cv["references"]:
                _add_styled_para(cell, rf, is_khmer=is_km, size_pt=9.1, color_rgb=txt_color, space_after=2.5, font_en=font_en, font_km=font_km)

    def _add_name_run(para, name_str: str, size_km: float = 19.5, size_en: float = 21.5, color_rgb: tuple[int, int, int] = (15, 35, 66)):
        txt = prepare_khmer_for_office(name_str, False) if is_km else name_str
        r = para.add_run(txt)
        if is_km:
            set_docx_khmer_font(r, font_name=FONT_KHMER_HEADING, size_pt=size_km, bold=False, color_rgb=color_rgb)
        else:
            _set_docx_english_font(r, font_name=font_en, size_pt=size_en, bold=True, color_rgb=color_rgb)
        return r

    # -------------------------------------------------------------------------
    # LAYOUT 1: Canva Executive 2-Column Left Sidebar
    # -------------------------------------------------------------------------
    if theme.layout == "sidebar_left":
        tbl = doc.add_table(rows=1, cols=2)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        _remove_table_borders(tbl)
        _set_row_min_height(tbl.rows[0], 10.6)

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
            p_pic.add_run().add_picture(io.BytesIO(processed_photo), width=Inches(1.48))

        sb_hdr_col = theme.secondary if theme.sidebar_bg[0] < 90 else theme.primary
        _populate_sidebar_sections(c_left, theme.sidebar_text, sb_hdr_col)

        p_name = c_right.paragraphs[0]
        p_name.paragraph_format.space_after = Pt(2)
        _add_name_run(p_name, cv["full_name"], 19.5, 22.0, theme.primary)

        if cv["job_title"]:
            p_jt = _add_styled_para(c_right, cv["job_title"], is_khmer=is_km, size_pt=11.5, bold=True, color_rgb=theme.secondary, space_after=8, font_en=font_en, font_km=font_km)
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
        _set_row_min_height(tbl.rows[0], 10.6)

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
        _add_name_run(p_name, cv["full_name"], 19.5, 22.0, theme.primary)
        if cv["job_title"]:
            p_jt = _add_styled_para(c_main, cv["job_title"], is_khmer=is_km, size_pt=11.5, bold=True, color_rgb=theme.secondary, space_after=8, font_en=font_en, font_km=font_km)
            _add_bottom_border_paragraph(p_jt, theme.primary, sz=14)
        _populate_main_sections(c_main)

        if processed_photo:
            p_pic = c_rail.paragraphs[0]
            p_pic.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_pic.paragraph_format.space_after = Pt(10)
            p_pic.add_run().add_picture(io.BytesIO(processed_photo), width=Inches(1.46))
        sb_hdr_col = theme.secondary if theme.sidebar_bg[0] < 90 else theme.primary
        _populate_sidebar_sections(c_rail, theme.sidebar_text, sb_hdr_col)

    # -------------------------------------------------------------------------
    # LAYOUT 3: Canva / FlowCV Soft-Tinted Header Card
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
        _add_name_run(p0, cv["full_name"], 19.5, 22.0, theme.primary)
        if cv["job_title"]:
            _add_styled_para(cl_c, cv["job_title"], is_khmer=is_km, size_pt=11.5, bold=True, color_rgb=theme.secondary, space_after=4, font_en=font_en, font_km=font_km)
        c_line = "  |  ".join(v for v in (cv["phone"], cv["email"], cv["address"]) if v)
        if c_line:
            _add_styled_para(cl_c, c_line, is_khmer=is_km, size_pt=9.2, color_rgb=(51, 65, 85), space_after=0, font_en=font_en, font_km=font_km)
        if processed_photo:
            pp = cr_c.paragraphs[0]
            pp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            pp.add_run().add_picture(io.BytesIO(processed_photo), width=Inches(1.34))

        _populate_main_sections(doc)
        if cv["skills"]:
            _section_hdr(doc, lbl["skills"], theme.primary, theme.secondary)
            _add_styled_para(doc, "  •  ".join(cv["skills"]), is_khmer=is_km, size_pt=10.0, bold=True, color_rgb=theme.primary, space_after=5, font_en=font_en, font_km=font_km)
        if cv["languages"]:
            _section_hdr(doc, lbl["languages"], theme.primary, theme.secondary)
            _add_styled_para(doc, "  •  ".join(cv["languages"]), is_khmer=is_km, size_pt=9.8, color_rgb=(30, 41, 59), space_after=5, font_en=font_en, font_km=font_km)
        if cv["references"]:
            _section_hdr(doc, lbl["references"], theme.primary, theme.secondary)
            for rf in cv["references"]:
                _add_styled_para(doc, rf, is_khmer=is_km, size_pt=9.6, color_rgb=(71, 85, 105), space_after=2, font_en=font_en, font_km=font_km)

    # -------------------------------------------------------------------------
    # LAYOUT 4: Executive Top Accent Stripe
    # -------------------------------------------------------------------------
    elif theme.layout == "exec_stripe":
        _add_dual_accent_rule(doc, theme.primary, theme.secondary, width_in=7.70, split=0.68)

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
        _add_name_run(p0, cv["full_name"], 20.0, 22.5, theme.primary)
        if cv["job_title"]:
            _add_styled_para(hl, cv["job_title"], is_khmer=is_km, size_pt=11.8, bold=True, color_rgb=theme.secondary, space_after=4, font_en=font_en, font_km=font_km)
        c_line = "  |  ".join(v for v in (cv["phone"], cv["email"], cv["address"]) if v)
        if c_line:
            _add_styled_para(hl, c_line, is_khmer=is_km, size_pt=9.3, color_rgb=(71, 85, 105), space_after=0, font_en=font_en, font_km=font_km)
        if processed_photo:
            pp = hr.paragraphs[0]
            pp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            pp.add_run().add_picture(io.BytesIO(processed_photo), width=Inches(1.22))

        _populate_main_sections(doc)
        if cv["skills"]:
            _section_hdr(doc, lbl["skills"], theme.primary, theme.secondary)
            _add_styled_para(doc, "  •  ".join(cv["skills"]), is_khmer=is_km, size_pt=10.0, color_rgb=(30, 41, 59), space_after=5, font_en=font_en, font_km=font_km)
        if cv["languages"]:
            _section_hdr(doc, lbl["languages"], theme.primary, theme.secondary)
            _add_styled_para(doc, "  •  ".join(cv["languages"]), is_khmer=is_km, size_pt=10.0, color_rgb=(30, 41, 59), space_after=5, font_en=font_en, font_km=font_km)
        if cv["references"]:
            _section_hdr(doc, lbl["references"], theme.primary, theme.secondary)
            for rf in cv["references"]:
                _add_styled_para(doc, rf, is_khmer=is_km, size_pt=9.8, color_rgb=(71, 85, 105), space_after=2, font_en=font_en, font_km=font_km)

    # -------------------------------------------------------------------------
    # LAYOUT 5: Canva Modern Full-Width Executive Header Banner + 2-Col Body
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
        if is_km:
            set_docx_khmer_font(r_lbl, font_name=font_km, size_pt=9.0, bold=True, color_rgb=(253, 224, 71))
        else:
            _set_docx_english_font(r_lbl, font_name=font_en, size_pt=9.0, bold=True, color_rgb=(253, 224, 71))

        _add_styled_para(hc_l, cv["full_name"], is_khmer=is_km, is_heading=True, size_pt=19.0 if is_km else 21.0, color_rgb=(255, 255, 255), space_after=3, font_en=font_en, font_km=font_km)
        if cv["job_title"]:
            _add_styled_para(hc_l, cv["job_title"], is_khmer=is_km, size_pt=11.2, bold=True, color_rgb=(226, 232, 240), space_after=0, font_en=font_en, font_km=font_km)

        if processed_photo:
            p_p = hc_r.paragraphs[0]
            p_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p_p.add_run().add_picture(io.BytesIO(processed_photo), width=Inches(1.36 if theme.photo_shape == "circle" else 1.22))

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
    # LAYOUT 6: 2026 Modern Timeline Accent Rail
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
        hl._tc.get_or_add_tcPr().append(parse_xml(f'<w:tcBorders {nsdecls("w")}><w:left w:val="single" w:sz="36" w:space="0" w:color="{_hex(theme.primary)}"/></w:tcBorders>'))

        p0 = hl.paragraphs[0]
        p0.paragraph_format.space_after = Pt(2)
        _add_name_run(p0, cv["full_name"], 19.5, 22.0, theme.primary)
        if cv["job_title"]:
            _add_styled_para(hl, cv["job_title"], is_khmer=is_km, size_pt=11.5, bold=True, color_rgb=theme.secondary, space_after=4, font_en=font_en, font_km=font_km)
        c_line = "  |  ".join(v for v in (cv["phone"], cv["email"], cv["address"], cv["linkedin_or_web"]) if v)
        if c_line:
            _add_styled_para(hl, c_line, is_khmer=is_km, size_pt=9.2, color_rgb=(51, 65, 85), space_after=0, font_en=font_en, font_km=font_km)
        if processed_photo:
            pp = hr.paragraphs[0]
            pp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            pp.add_run().add_picture(io.BytesIO(processed_photo), width=Inches(1.30))

        if cv["summary"]:
            _section_hdr(doc, lbl["summary"], theme.primary, theme.secondary)
            _add_styled_para(doc, cv["summary"], is_khmer=is_km, size_pt=10.0, color_rgb=(30, 41, 59), space_after=6, line_spacing=1.22, font_en=font_en, font_km=font_km)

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
                _add_styled_para(c_dt, exp.get("period") or "—", is_khmer=is_km, size_pt=9.3, bold=True, color_rgb=theme.secondary, space_after=0, font_en=font_en, font_km=font_km)
                _add_styled_para(c_det, exp["role"], is_khmer=is_km, size_pt=10.6, bold=True, color_rgb=theme.primary, space_after=1, font_en=font_en, font_km=font_km)
                if exp.get("organization"):
                    _add_styled_para(c_det, exp["organization"], is_khmer=is_km, size_pt=9.6, italic=True, color_rgb=(71, 85, 105), space_after=2, font_en=font_en, font_km=font_km)
                for b in exp.get("bullets") or []:
                    _add_styled_para(c_det, b, is_khmer=is_km, size_pt=9.8, color_rgb=(30, 41, 59), space_after=2, line_spacing=1.22, font_en=font_en, font_km=font_km, bullet=True)

        if cv["education"]:
            _section_hdr(doc, lbl["education"], theme.primary, theme.secondary)
            for edu in cv["education"]:
                deg = edu["degree"] + (f"  |  {edu['period']}" if edu.get("period") else "")
                _add_styled_para(doc, deg, is_khmer=is_km, size_pt=10.4, bold=True, color_rgb=theme.primary, space_before=3, space_after=1, font_en=font_en, font_km=font_km)
                inst = " — ".join(v for v in (edu.get("institution"), edu.get("details")) if v)
                if inst:
                    _add_styled_para(doc, inst, is_khmer=is_km, size_pt=9.6, color_rgb=(71, 85, 105), space_after=3, font_en=font_en, font_km=font_km)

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
                _add_styled_para(gl, "  •  ".join(cv["skills"]), is_khmer=is_km, size_pt=9.8, color_rgb=(30, 41, 59), space_after=3, font_en=font_en, font_km=font_km)
            if cv["languages"]:
                _section_hdr(gr, lbl["languages"], theme.primary, theme.secondary)
                for lg in cv["languages"]:
                    _add_styled_para(gr, lg, is_khmer=is_km, size_pt=9.6, color_rgb=(30, 41, 59), space_after=2, font_en=font_en, font_km=font_km, bullet=True)

        if cv["certifications"]:
            _section_hdr(doc, lbl["certifications"], theme.primary, theme.secondary)
            for c in cv["certifications"]:
                _add_styled_para(doc, c, is_khmer=is_km, size_pt=9.8, color_rgb=(30, 41, 59), space_after=2, font_en=font_en, font_km=font_km, bullet=True)
        if cv["references"]:
            _section_hdr(doc, lbl["references"], theme.primary, theme.secondary)
            for rf in cv["references"]:
                _add_styled_para(doc, rf, is_khmer=is_km, size_pt=9.6, color_rgb=(71, 85, 105), space_after=2, font_en=font_en, font_km=font_km)

    # -------------------------------------------------------------------------
    # LAYOUT 7: Dual-Accent Executive Banner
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
        _add_name_run(p_top, cv["full_name"], 19.0, 21.5, (255, 255, 255))
        if cv["job_title"]:
            _add_styled_para(hc_l, cv["job_title"], is_khmer=is_km, size_pt=11.3, bold=True, color_rgb=(226, 232, 240), space_after=3, font_en=font_en, font_km=font_km)
        c_top = "  |  ".join(v for v in (cv["phone"], cv["email"]) if v)
        if c_top:
            _add_styled_para(hc_l, c_top, is_khmer=is_km, size_pt=9.2, color_rgb=(241, 245, 249), space_after=0, font_en=font_en, font_km=font_km)

        if processed_photo:
            pp = hc_r.paragraphs[0]
            pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pp.add_run().add_picture(io.BytesIO(processed_photo), width=Inches(1.34 if theme.photo_shape == "circle" else 1.20))
        else:
            hc_r.paragraphs[0].text = ""
            _add_styled_para(hc_r, lbl["cv_header"], is_khmer=is_km, is_heading=True, size_pt=10.0, color_rgb=(255, 255, 255), align=WD_ALIGN_PARAGRAPH.CENTER, font_en=font_en, font_km=font_km)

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
    # LAYOUT 8: Canva Angled Hero Banner + 2-Col Sidebar (Katie Slater style)
    # -------------------------------------------------------------------------
    elif theme.layout == "canva_angled_hero":
        p_ban = doc.add_paragraph()
        p_ban.paragraph_format.space_before = Pt(0)
        p_ban.paragraph_format.space_after = Pt(0)
        p_ban.paragraph_format.line_spacing = 1.0
        p_ban.add_run().add_picture(io.BytesIO(_render_canva_angled_banner_png(theme.primary, theme.secondary)), width=Inches(7.70))

        tbl = doc.add_table(rows=1, cols=2)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        _remove_table_borders(tbl)
        _set_row_min_height(tbl.rows[0], 9.35)
        c_left, c_right = tbl.rows[0].cells[0], tbl.rows[0].cells[1]
        c_left.width = Inches(2.55)
        c_right.width = Inches(5.15)
        c_left.vertical_alignment = WD_ALIGN_VERTICAL.TOP
        c_right.vertical_alignment = WD_ALIGN_VERTICAL.TOP
        _set_cell_shading(c_left, theme.sidebar_bg)
        _set_cell_margins(c_left, top_dxa=180, bottom_dxa=220, left_dxa=200, right_dxa=180)
        _set_cell_margins(c_right, top_dxa=180, bottom_dxa=220, left_dxa=240, right_dxa=140)
        c_left.paragraphs[0].text = ""
        c_right.paragraphs[0].text = ""

        if processed_photo:
            p_pic = c_left.paragraphs[0]
            p_pic.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_pic.paragraph_format.space_after = Pt(8)
            p_pic.add_run().add_picture(io.BytesIO(processed_photo), width=Inches(1.46))

        _populate_sidebar_sections(c_left, theme.sidebar_text, theme.primary)
        p_name = c_right.paragraphs[0]
        p_name.paragraph_format.space_after = Pt(2)
        _add_name_run(p_name, cv["full_name"], 19.5, 22.0, theme.primary)
        if cv["job_title"]:
            p_jt = _add_styled_para(c_right, cv["job_title"], is_khmer=is_km, size_pt=11.5, bold=True, color_rgb=theme.secondary, space_after=8, font_en=font_en, font_km=font_km)
            _add_bottom_border_paragraph(p_jt, theme.secondary, sz=14)
        _populate_main_sections(c_right)

    # -------------------------------------------------------------------------
    # LAYOUT 9: Novoresume Executive Header + Dark Pill Contact Banner (Martin Lane)
    # -------------------------------------------------------------------------
    elif theme.layout == "novoresume_pill_bar":
        hdr_tbl = doc.add_table(rows=1, cols=2)
        hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        hdr_tbl.autofit = False
        _remove_table_borders(hdr_tbl)
        hl, hr = hdr_tbl.rows[0].cells[0], hdr_tbl.rows[0].cells[1]
        hl.width = Inches(6.05)
        hr.width = Inches(1.65)
        hl.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        hr.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_margins(hl, top_dxa=40, bottom_dxa=80, left_dxa=20, right_dxa=80)
        _set_cell_margins(hr, top_dxa=20, bottom_dxa=80, left_dxa=40, right_dxa=20)
        p_nm = hl.paragraphs[0]
        p_nm.paragraph_format.space_after = Pt(2)
        _add_name_run(p_nm, cv["full_name"], 20.0, 22.5, theme.primary)
        if cv["job_title"]:
            _add_styled_para(hl, cv["job_title"], is_khmer=is_km, size_pt=12.0, bold=True, color_rgb=theme.secondary, space_after=0, font_en=font_en, font_km=font_km)
        if processed_photo:
            pp = hr.paragraphs[0]
            pp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            pp.add_run().add_picture(io.BytesIO(processed_photo), width=Inches(1.12))

        bar_items = [(it, val) for it, val in (("email", cv["email"]), ("phone", cv["phone"]), ("location", cv["address"]), ("web", cv["linkedin_or_web"])) if val]
        if bar_items:
            rows_n = 2 if len(bar_items) > 2 else 1
            c_tbl = doc.add_table(rows=rows_n, cols=2)
            c_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            c_tbl.autofit = False
            _remove_table_borders(c_tbl)
            for r_i in range(rows_n):
                for c_i in range(2):
                    cell = c_tbl.rows[r_i].cells[c_i]
                    cell.width = Inches(3.85)
                    _set_cell_shading(cell, theme.primary)
                    _set_cell_margins(cell, top_dxa=65, bottom_dxa=65, left_dxa=180, right_dxa=140)
                    idx_item = r_i * 2 + c_i
                    if idx_item < len(bar_items):
                        it, val = bar_items[idx_item]
                        _add_icon_contact_para(cell, it, val, is_khmer=is_km, color_rgb=(248, 250, 252), icon_rgb=(255, 255, 255), font_en=font_en, font_km=font_km, size_pt=9.1, space_after=0, target_para=cell.paragraphs[0])

        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(3)
        _add_dual_accent_rule(doc, theme.primary, theme.secondary, width_in=7.70, split=0.35)
        _populate_main_sections(doc)
        if cv["skills"]:
            _section_hdr(doc, lbl["skills"], theme.primary, theme.secondary)
            _add_styled_para(doc, "  •  ".join(cv["skills"]), is_khmer=is_km, size_pt=10.0, color_rgb=(30, 41, 59), space_after=5, font_en=font_en, font_km=font_km)
        if cv["languages"]:
            _section_hdr(doc, lbl["languages"], theme.primary, theme.secondary)
            _add_styled_para(doc, "  •  ".join(cv["languages"]), is_khmer=is_km, size_pt=10.0, color_rgb=(30, 41, 59), space_after=5, font_en=font_en, font_km=font_km)
        if cv["references"]:
            _section_hdr(doc, lbl["references"], theme.primary, theme.secondary)
            for rf in cv["references"]:
                _add_styled_para(doc, rf, is_khmer=is_km, size_pt=9.8, color_rgb=(71, 85, 105), space_after=2, font_en=font_en, font_km=font_km)

    # -------------------------------------------------------------------------
    # LAYOUT 10: Minimal Framed Executive Box (Paris / Geneva / Harvard)
    # -------------------------------------------------------------------------
    elif theme.layout == "minimal_framed_box":
        f_tbl = doc.add_table(rows=1, cols=2 if processed_photo else 1)
        f_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        f_tbl.autofit = False
        f_cells = f_tbl.rows[0].cells
        if processed_photo:
            f_cells[0].width = Inches(5.85)
            f_cells[1].width = Inches(1.85)
        else:
            f_cells[0].width = Inches(7.70)
        for fc in f_cells:
            _set_cell_shading(fc, theme.accent_soft)
            _set_cell_margins(fc, top_dxa=180, bottom_dxa=180, left_dxa=240, right_dxa=180)
            tcPr_f = fc._tc.get_or_add_tcPr()
            _insert_tcpr_ordered(
                tcPr_f,
                parse_xml(
                    f'<w:tcBorders {nsdecls("w")}>'
                    f'<w:top w:val="single" w:sz="14" w:space="0" w:color="{_hex(theme.primary)}"/>'
                    f'<w:bottom w:val="single" w:sz="14" w:space="0" w:color="{_hex(theme.secondary)}"/>'
                    f'<w:left w:val="single" w:sz="6" w:space="0" w:color="{_hex(theme.primary)}"/>'
                    f'<w:right w:val="single" w:sz="6" w:space="0" w:color="{_hex(theme.primary)}"/>'
                    f'</w:tcBorders>'
                ),
            )
        p0 = f_cells[0].paragraphs[0]
        p0.paragraph_format.space_after = Pt(2)
        _add_name_run(p0, cv["full_name"], 19.5, 22.0, theme.primary)
        if cv["job_title"]:
            _add_styled_para(f_cells[0], cv["job_title"], is_khmer=is_km, size_pt=11.5, bold=True, color_rgb=theme.secondary, space_after=4, font_en=font_en, font_km=font_km)
        c_line = "  |  ".join(v for v in (cv["phone"], cv["email"], cv["address"], cv["linkedin_or_web"]) if v)
        if c_line:
            _add_styled_para(f_cells[0], c_line, is_khmer=is_km, size_pt=9.2, color_rgb=(51, 65, 85), space_after=0, font_en=font_en, font_km=font_km)
        if processed_photo:
            pp = f_cells[1].paragraphs[0]
            pp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            pp.add_run().add_picture(io.BytesIO(processed_photo), width=Inches(1.22))

        _populate_main_sections(doc)
        if cv["skills"]:
            _section_hdr(doc, lbl["skills"], theme.primary, theme.secondary)
            _add_styled_para(doc, "  •  ".join(cv["skills"]), is_khmer=is_km, size_pt=10.0, color_rgb=(30, 41, 59), space_after=5, font_en=font_en, font_km=font_km)
        if cv["languages"]:
            _section_hdr(doc, lbl["languages"], theme.primary, theme.secondary)
            _add_styled_para(doc, "  •  ".join(cv["languages"]), is_khmer=is_km, size_pt=10.0, color_rgb=(30, 41, 59), space_after=5, font_en=font_en, font_km=font_km)
        if cv["references"]:
            _section_hdr(doc, lbl["references"], theme.primary, theme.secondary)
            for rf in cv["references"]:
                _add_styled_para(doc, rf, is_khmer=is_km, size_pt=9.8, color_rgb=(71, 85, 105), space_after=2, font_en=font_en, font_km=font_km)

    # -------------------------------------------------------------------------
    # LAYOUT 11: Modern Bento Cards Grid (Tinted Bento Hero + Highlight Cards)
    # -------------------------------------------------------------------------
    elif theme.layout == "modern_bento_cards":
        h_tbl = doc.add_table(rows=1, cols=2)
        h_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        h_tbl.autofit = False
        _remove_table_borders(h_tbl)
        hl, hr = h_tbl.rows[0].cells[0], h_tbl.rows[0].cells[1]
        hl.width = Inches(5.65)
        hr.width = Inches(2.05)
        _set_cell_shading(hl, theme.primary)
        _set_cell_shading(hr, theme.accent_soft)
        _set_cell_margins(hl, top_dxa=200, bottom_dxa=200, left_dxa=240, right_dxa=140)
        _set_cell_margins(hr, top_dxa=140, bottom_dxa=140, left_dxa=120, right_dxa=120)
        p0 = hl.paragraphs[0]
        p0.paragraph_format.space_after = Pt(2)
        _add_name_run(p0, cv["full_name"], 19.5, 22.0, (255, 255, 255))
        if cv["job_title"]:
            _add_styled_para(hl, cv["job_title"], is_khmer=is_km, size_pt=11.3, bold=True, color_rgb=(226, 232, 240), space_after=4, font_en=font_en, font_km=font_km)
        c_top = "  |  ".join(v for v in (cv["phone"], cv["email"], cv["address"]) if v)
        if c_top:
            _add_styled_para(hl, c_top, is_khmer=is_km, size_pt=9.0, color_rgb=(241, 245, 249), space_after=0, font_en=font_en, font_km=font_km)
        if processed_photo:
            pp = hr.paragraphs[0]
            pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pp.add_run().add_picture(io.BytesIO(processed_photo), width=Inches(1.26))
        else:
            _add_styled_para(hr, lbl["cv_header"], is_khmer=is_km, is_heading=True, size_pt=10.5, color_rgb=theme.primary, align=WD_ALIGN_PARAGRAPH.CENTER, font_en=font_en, font_km=font_km, target_para=hr.paragraphs[0])

        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(3)
        sp.paragraph_format.space_after = Pt(3)

        # Bento highlight card for PROFESSIONAL SUMMARY
        if cv["summary"]:
            sum_tbl = doc.add_table(rows=1, cols=1)
            sum_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            sum_tbl.autofit = False
            _remove_table_borders(sum_tbl)
            sc = sum_tbl.rows[0].cells[0]
            sc.width = Inches(7.70)
            _set_cell_shading(sc, theme.accent_soft)
            _set_cell_margins(sc, top_dxa=120, bottom_dxa=120, left_dxa=200, right_dxa=180)
            _add_styled_para(sc, lbl["summary"], is_khmer=is_km, is_heading=True, size_pt=10.5, color_rgb=theme.primary, space_after=3, font_en=font_en, font_km=font_km, target_para=sc.paragraphs[0])
            _add_styled_para(sc, cv["summary"], is_khmer=is_km, size_pt=9.9, color_rgb=(30, 41, 59), space_after=0, line_spacing=1.22, font_en=font_en, font_km=font_km)

        # Render rest (avoiding duplicate summary by passing shallow copy without summary)
        cv_rest = dict(cv, summary="")
        if cv_rest["experiences"]:
            _section_hdr(doc, lbl["experience"], theme.primary, theme.secondary)
            for exp in cv_rest["experiences"]:
                role_line = exp["role"] + (f"  |  {exp['period']}" if exp.get("period") else "")
                _add_styled_para(doc, role_line, is_khmer=is_km, size_pt=10.6, bold=True, color_rgb=theme.primary, space_before=4, space_after=1, font_en=font_en, font_km=font_km)
                if exp.get("organization"):
                    _add_styled_para(doc, exp["organization"], is_khmer=is_km, size_pt=9.6, italic=True, color_rgb=theme.secondary, space_after=2, font_en=font_en, font_km=font_km)
                for b in exp.get("bullets") or []:
                    _add_styled_para(doc, b, is_khmer=is_km, size_pt=9.8, color_rgb=(30, 41, 59), space_after=2, line_spacing=1.22, font_en=font_en, font_km=font_km, bullet=True)
        if cv_rest["education"]:
            _section_hdr(doc, lbl["education"], theme.primary, theme.secondary)
            for edu in cv_rest["education"]:
                deg = edu["degree"] + (f"  |  {edu['period']}" if edu.get("period") else "")
                _add_styled_para(doc, deg, is_khmer=is_km, size_pt=10.4, bold=True, color_rgb=theme.primary, space_before=4, space_after=1, font_en=font_en, font_km=font_km)
                inst = " — ".join(v for v in (edu.get("institution"), edu.get("details")) if v)
                if inst:
                    _add_styled_para(doc, inst, is_khmer=is_km, size_pt=9.6, color_rgb=(71, 85, 105), space_after=3, font_en=font_en, font_km=font_km)

        b_tbl = doc.add_table(rows=1, cols=2)
        b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        b_tbl.autofit = False
        _remove_table_borders(b_tbl)
        bl, br = b_tbl.rows[0].cells[0], b_tbl.rows[0].cells[1]
        bl.width = Inches(4.50)
        br.width = Inches(3.20)
        _set_cell_margins(bl, top_dxa=80, bottom_dxa=80, left_dxa=40, right_dxa=140)
        _set_cell_margins(br, top_dxa=80, bottom_dxa=80, left_dxa=120, right_dxa=40)
        bl.paragraphs[0].text = ""
        br.paragraphs[0].text = ""
        if cv["skills"]:
            _section_hdr(bl, lbl["skills"], theme.primary, theme.secondary)
            _add_styled_para(bl, "  •  ".join(cv["skills"]), is_khmer=is_km, size_pt=9.8, color_rgb=(30, 41, 59), space_after=3, font_en=font_en, font_km=font_km)
        if cv["languages"]:
            _section_hdr(br, lbl["languages"], theme.primary, theme.secondary)
            for lg in cv["languages"]:
                _add_styled_para(br, lg, is_khmer=is_km, size_pt=9.6, color_rgb=(30, 41, 59), space_after=2, font_en=font_en, font_km=font_km, bullet=True)
        if cv["certifications"]:
            _section_hdr(doc, lbl["certifications"], theme.primary, theme.secondary)
            for c in cv["certifications"]:
                _add_styled_para(doc, c, is_khmer=is_km, size_pt=9.8, color_rgb=(30, 41, 59), space_after=2, font_en=font_en, font_km=font_km, bullet=True)
        if cv["references"]:
            _section_hdr(doc, lbl["references"], theme.primary, theme.secondary)
            for rf in cv["references"]:
                _add_styled_para(doc, rf, is_khmer=is_km, size_pt=9.8, color_rgb=(71, 85, 105), space_after=2, font_en=font_en, font_km=font_km)

    # -------------------------------------------------------------------------
    # LAYOUT 12: International Harvard / UN / World Bank ATS Classic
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
        _add_name_run(p0, cv["full_name"], 19.5, 22.0, theme.primary)

        if cv["job_title"]:
            _add_styled_para(hc_l, cv["job_title"], is_khmer=is_km, size_pt=11.5, bold=True, color_rgb=theme.secondary, space_after=4, font_en=font_en, font_km=font_km)
        contact_line = "  |  ".join(v for v in (cv["phone"], cv["email"], cv["address"], cv["linkedin_or_web"]) if v)
        if contact_line:
            _add_styled_para(hc_l, contact_line, is_khmer=is_km, size_pt=9.3, color_rgb=(71, 85, 105), space_after=2, font_en=font_en, font_km=font_km)

        if processed_photo:
            p_p = hc_r.paragraphs[0]
            p_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p_p.add_run().add_picture(io.BytesIO(processed_photo), width=Inches(1.20))

        div = doc.add_paragraph()
        div.paragraph_format.space_after = Pt(4)
        _add_bottom_border_paragraph(div, theme.primary, sz=18)

        _populate_main_sections(doc)

        if cv["skills"]:
            _section_hdr(doc, lbl["skills"], theme.primary, theme.secondary)
            _add_styled_para(doc, "  •  ".join(cv["skills"]), is_khmer=is_km, size_pt=10.0, color_rgb=(30, 41, 59), space_after=5, font_en=font_en, font_km=font_km)
        if cv["languages"]:
            _section_hdr(doc, lbl["languages"], theme.primary, theme.secondary)
            _add_styled_para(doc, "  •  ".join(cv["languages"]), is_khmer=is_km, size_pt=10.0, color_rgb=(30, 41, 59), space_after=5, font_en=font_en, font_km=font_km)
        if cv["references"]:
            _section_hdr(doc, lbl["references"], theme.primary, theme.secondary)
            for rf in cv["references"]:
                _add_styled_para(doc, rf, is_khmer=is_km, size_pt=9.8, color_rgb=(71, 85, 105), space_after=2, font_en=font_en, font_km=font_km)

    return processed_photo


# =============================================================================
# Pure English Publication-Grade Cover Letter Renderer (Canva & Novoresume)
# =============================================================================
def _render_pure_english_cover_letter(
    doc: Document,
    cv_en: dict[str, Any],
    theme: CVTemplateTheme,
    photo_bytes: Optional[bytes],
    font_en: str = "Calibri",
) -> None:
    """
    Renders a 100% Pure International English Cover Letter modeled directly on
    modern Canva (2-Column Sidebar) and Novoresume (Executive Banner) standards.
    ZERO Khmer characters, ZERO emojis, LEFT-aligned crisp paragraphs.
    """
    doc.add_page_break()
    cl = cv_en.get("cover_letter") or {}
    date_str = datetime.now().strftime("%B %d, %Y")
    rec_name = (cl.get("recipient_name") or cl.get("recipient_title") or "Hiring Manager").strip()
    rec_title = (cl.get("recipient_title") or "").strip()
    if rec_title.lower() == rec_name.lower():
        rec_title = ""
    comp = (cl.get("company_name") or "").strip()
    comp_addr = (cl.get("company_address") or "").strip()
    salutation = (cl.get("salutation") or f"Dear {rec_name},").strip()
    paragraphs = cl.get("paragraphs") or []
    sign_off = (cl.get("sign_off") or "Sincerely,").strip()

    use_canva_sidebar = theme.layout in ("sidebar_left", "sidebar_right", "split_card", "canva_angled_hero")

    cl_photo: Optional[bytes] = None
    if photo_bytes:
        try:
            cl_photo = process_cv_photo(
                photo_bytes,
                shape="circle" if use_canva_sidebar else theme.photo_shape,
                border_rgb=theme.secondary,
                bg_rgb=theme.sidebar_bg if use_canva_sidebar else (255, 255, 255),
            )
        except Exception:
            cl_photo = None

    def _write_letter_body(container):
        # 2-col top Recipient (Left) + Date (Right)
        top_tbl = container.add_table(rows=1, cols=2)
        top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        top_tbl.autofit = False
        _remove_table_borders(top_tbl)
        c_rec, c_dt = top_tbl.rows[0].cells[0], top_tbl.rows[0].cells[1]
        c_rec.width = Inches(3.25 if use_canva_sidebar else 5.20)
        c_dt.width = Inches(1.70 if use_canva_sidebar else 2.50)
        _set_cell_margins(c_rec, top_dxa=20, bottom_dxa=60, left_dxa=0, right_dxa=60)
        _set_cell_margins(c_dt, top_dxa=20, bottom_dxa=60, left_dxa=40, right_dxa=0)

        c_rec.paragraphs[0].text = ""
        c_dt.paragraphs[0].text = ""
        first_rec_para = c_rec.paragraphs[0]
        if not use_canva_sidebar:
            _add_styled_para(c_rec, "To:", is_khmer=False, size_pt=9.5, italic=True, color_rgb=(100, 116, 139), space_after=1, font_en=font_en, target_para=first_rec_para)
            _add_styled_para(c_rec, rec_name, is_khmer=False, size_pt=10.8, bold=True, color_rgb=(15, 23, 42), space_after=1, font_en=font_en)
        else:
            _add_styled_para(c_rec, rec_name, is_khmer=False, size_pt=10.8, bold=True, color_rgb=(15, 23, 42), space_after=1, font_en=font_en, target_para=first_rec_para)
        if rec_title:
            _add_styled_para(c_rec, rec_title, is_khmer=False, size_pt=9.8, color_rgb=(71, 85, 105), space_after=1, font_en=font_en)
        if comp:
            _add_styled_para(c_rec, comp, is_khmer=False, size_pt=10.0, bold=not use_canva_sidebar, color_rgb=(51, 65, 85), space_after=1, font_en=font_en)
        if comp_addr:
            _add_styled_para(c_rec, comp_addr, is_khmer=False, size_pt=9.5, color_rgb=(71, 85, 105), space_after=2, font_en=font_en)

        p_dt = c_dt.paragraphs[0]
        p_dt.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        r_dt = p_dt.add_run(date_str)
        _set_docx_english_font(r_dt, font_name=font_en, size_pt=10.0, bold=True, color_rgb=(30, 41, 59))

        if not use_canva_sidebar:
            _add_dual_accent_rule(container, theme.primary, theme.secondary, width_in=7.70, split=0.35)

        if cl.get("subject"):
            _add_styled_para(
                container,
                f"Subject: {cl['subject']}",
                is_khmer=False,
                size_pt=10.4,
                bold=True,
                color_rgb=theme.primary,
                space_before=10,
                space_after=8,
                font_en=font_en,
            )

        _add_styled_para(container, salutation, is_khmer=False, size_pt=10.5, bold=True, color_rgb=(15, 23, 42), space_before=6, space_after=9, font_en=font_en)

        for p_txt in paragraphs:
            _add_styled_para(
                container,
                p_txt,
                is_khmer=False,
                size_pt=10.0,
                color_rgb=(30, 41, 59),
                align=WD_ALIGN_PARAGRAPH.LEFT,
                space_after=8.5,
                line_spacing=1.22,
                font_en=font_en,
            )

        if not any("thank you" in p.lower() for p in paragraphs):
            _add_styled_para(container, "Thank you for your consideration.", is_khmer=False, size_pt=10.0, color_rgb=(30, 41, 59), space_before=2, space_after=10, font_en=font_en)

        if not use_canva_sidebar:
            _add_dual_accent_rule(container, theme.primary, theme.secondary, width_in=7.70, split=0.35)

        _add_styled_para(container, sign_off, is_khmer=False, size_pt=10.2, color_rgb=(71, 85, 105), space_before=10, space_after=16, font_en=font_en)
        _add_styled_para(container, cv_en["full_name"], is_khmer=False, size_pt=11.0, bold=True, color_rgb=theme.primary, space_after=1, font_en=font_en)
        if cv_en.get("job_title"):
            _add_styled_para(container, cv_en["job_title"], is_khmer=False, size_pt=9.5, color_rgb=(100, 116, 139), space_after=0, font_en=font_en)

    # -------------------------------------------------------------------------
    # STYLE A: Canva 2-Column Sidebar Cover Letter (Katie Slater reference style)
    # -------------------------------------------------------------------------
    if use_canva_sidebar:
        if theme.layout == "canva_angled_hero":
            p_ban = doc.add_paragraph()
            p_ban.paragraph_format.space_before = Pt(0)
            p_ban.paragraph_format.space_after = Pt(0)
            p_ban.paragraph_format.line_spacing = 1.0
            p_ban.add_run().add_picture(io.BytesIO(_render_canva_angled_banner_png(theme.primary, theme.secondary)), width=Inches(7.70))
        else:
            _add_dual_accent_rule(doc, theme.primary, theme.secondary, width_in=7.70, split=0.45)

        tbl = doc.add_table(rows=1, cols=2)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        _remove_table_borders(tbl)
        _set_row_min_height(tbl.rows[0], 9.25 if theme.layout == "canva_angled_hero" else 10.4)
        c_sb, c_bd = tbl.rows[0].cells[0], tbl.rows[0].cells[1]
        c_sb.width = Inches(2.55)
        c_bd.width = Inches(5.15)
        c_sb.vertical_alignment = WD_ALIGN_VERTICAL.TOP
        c_bd.vertical_alignment = WD_ALIGN_VERTICAL.TOP
        _set_cell_shading(c_sb, theme.sidebar_bg)
        _set_cell_margins(c_sb, top_dxa=220, bottom_dxa=240, left_dxa=190, right_dxa=170)
        _set_cell_margins(c_bd, top_dxa=220, bottom_dxa=240, left_dxa=240, right_dxa=120)

        c_sb.paragraphs[0].text = ""
        c_bd.paragraphs[0].text = ""

        is_dark_sb = (theme.sidebar_bg[0] + theme.sidebar_bg[1] + theme.sidebar_bg[2]) < 360
        sb_txt = theme.sidebar_text
        sb_hdr = theme.secondary if is_dark_sb else theme.primary
        icon_rgb = (248, 250, 252) if is_dark_sb else theme.secondary

        if cl_photo:
            pp = c_sb.paragraphs[0]
            pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pp.paragraph_format.space_after = Pt(10)
            pp.add_run().add_picture(io.BytesIO(cl_photo), width=Inches(1.36))

        _add_styled_para(c_sb, cv_en["full_name"].upper(), is_khmer=False, size_pt=13.5, bold=True, color_rgb=(255, 255, 255) if is_dark_sb else theme.primary, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=2, font_en=font_en)
        if cv_en.get("job_title"):
            p_sub = _add_styled_para(c_sb, cv_en["job_title"].upper(), is_khmer=False, size_pt=8.8, bold=True, color_rgb=theme.secondary, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8, font_en=font_en)
            _add_bottom_border_paragraph(p_sub, theme.secondary, sz=8)

        if cv_en.get("summary"):
            _add_styled_para(c_sb, "PROFILE", is_khmer=False, size_pt=9.8, bold=True, color_rgb=sb_hdr, space_before=6, space_after=3, font_en=font_en)
            short_prof = cv_en["summary"][:210].rsplit(" ", 1)[0] + ("..." if len(cv_en["summary"]) > 210 else "")
            _add_styled_para(c_sb, short_prof, is_khmer=False, size_pt=8.8, color_rgb=sb_txt, space_after=6, line_spacing=1.20, font_en=font_en)

        if cv_en.get("skills"):
            _add_styled_para(c_sb, "SKILLS", is_khmer=False, size_pt=9.8, bold=True, color_rgb=sb_hdr, space_before=6, space_after=3, font_en=font_en)
            track = (71, 85, 105) if is_dark_sb else (203, 213, 225)
            for idx_sk, sk in enumerate(cv_en["skills"][:4]):
                _add_styled_para(c_sb, sk, is_khmer=False, size_pt=8.8, color_rgb=sb_txt, space_after=1.5, font_en=font_en)
                pct = [92, 85, 78, 88][idx_sk % 4]
                pb = c_sb.add_paragraph()
                pb.paragraph_format.space_before = Pt(0)
                pb.paragraph_format.space_after = Pt(4)
                pb.paragraph_format.line_spacing = 1.0
                pb.add_run().add_picture(io.BytesIO(_render_skill_bar_png(pct, theme.secondary, track)), width=Inches(1.85))

        _add_styled_para(c_sb, "CONTACT", is_khmer=False, size_pt=9.8, bold=True, color_rgb=sb_hdr, space_before=6, space_after=3, font_en=font_en)
        for itype, val in (("phone", cv_en["phone"]), ("email", cv_en["email"]), ("location", cv_en["address"]), ("web", cv_en["linkedin_or_web"])):
            if val:
                _add_icon_contact_para(c_sb, itype, val, is_khmer=False, color_rgb=sb_txt, icon_rgb=icon_rgb, font_en=font_en, size_pt=8.7, space_after=3)

        _write_letter_body(c_bd)
        # Drop initial empty paragraph in right body cell so top aligns cleanly
        if len(c_bd.paragraphs) > 1 and not c_bd.paragraphs[0].text.strip():
            try:
                c_bd.paragraphs[0]._element.getparent().remove(c_bd.paragraphs[0]._element)
            except Exception:
                pass
        return

    # -------------------------------------------------------------------------
    # STYLE B: Novoresume Executive Header + Dark Contact Bar (Martin Lane style)
    # -------------------------------------------------------------------------
    top_hdr = doc.add_table(rows=1, cols=2)
    top_hdr.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_hdr.autofit = False
    _remove_table_borders(top_hdr)
    hl, hr = top_hdr.rows[0].cells[0], top_hdr.rows[0].cells[1]
    hl.width = Inches(6.05)
    hr.width = Inches(1.65)
    hl.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    hr.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    _set_cell_margins(hl, top_dxa=40, bottom_dxa=80, left_dxa=20, right_dxa=80)
    _set_cell_margins(hr, top_dxa=20, bottom_dxa=80, left_dxa=40, right_dxa=20)

    p_nm = hl.paragraphs[0]
    p_nm.paragraph_format.space_after = Pt(1)
    r_nm = p_nm.add_run(cv_en["full_name"])
    _set_docx_english_font(r_nm, font_name=font_en, size_pt=22.0, bold=True, color_rgb=theme.primary)
    if cv_en.get("job_title"):
        _add_styled_para(hl, cv_en["job_title"], is_khmer=False, size_pt=12.0, bold=True, color_rgb=theme.secondary, space_after=0, font_en=font_en)
    if cl_photo:
        pr = hr.paragraphs[0]
        pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        pr.add_run().add_picture(io.BytesIO(cl_photo), width=Inches(1.05))

    # Full-width dark-shaded contact bar (2x2 grid)
    bar_items = [(it, val) for it, val in (("email", cv_en["email"]), ("phone", cv_en["phone"]), ("location", cv_en["address"]), ("web", cv_en["linkedin_or_web"])) if val]
    if bar_items:
        rows_n = 2 if len(bar_items) > 2 else 1
        c_tbl = doc.add_table(rows=rows_n, cols=2)
        c_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        c_tbl.autofit = False
        _remove_table_borders(c_tbl)
        for r_i in range(rows_n):
            for c_i in range(2):
                cell = c_tbl.rows[r_i].cells[c_i]
                cell.width = Inches(3.85)
                _set_cell_shading(cell, theme.primary)
                _set_cell_margins(cell, top_dxa=70, bottom_dxa=70, left_dxa=180, right_dxa=140)
                cell.paragraphs[0].text = ""
                idx_item = r_i * 2 + c_i
                if idx_item < len(bar_items):
                    it, val = bar_items[idx_item]
                    _add_icon_contact_para(cell, it, val, is_khmer=False, color_rgb=(248, 250, 252), icon_rgb=(255, 255, 255), font_en=font_en, size_pt=9.1, space_after=0, target_para=cell.paragraphs[0])

        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(4)
        sp.paragraph_format.space_after = Pt(6)

    _write_letter_body(doc)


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
    font_en: str = "Calibri",
    font_km: str = FONT_KHMER_BODY,
    custom_primary: str = "",
    custom_secondary: str = "",
) -> ConversionReport:
    """
    1-Click Generator for Canva/Novoresume Standard CV + Pure English Cover Letter (.docx).
    Strict Language Purity: Pure Khmer CV (`km`), Pure English CV (`en`), or Both (`both`).
    Cover Letter is ALWAYS generated in 100% Pure International English.
    """
    ai = AIClient(ai_config)
    base_theme = CV_THEMES.get(template_id, CV_THEMES["canva_navy_sidebar"])
    cp_rgb = _parse_hex_rgb(custom_primary)
    cs_rgb = _parse_hex_rgb(custom_secondary)
    if cp_rgb or cs_rgb:
        theme = CVTemplateTheme(
            id=base_theme.id,
            category=base_theme.category,
            name_km=base_theme.name_km,
            badge="Custom Color",
            layout=base_theme.layout,
            primary=cp_rgb or base_theme.primary,
            secondary=cs_rgb or base_theme.secondary,
            sidebar_bg=base_theme.sidebar_bg,
            sidebar_text=base_theme.sidebar_text,
            accent_soft=base_theme.accent_soft,
            photo_shape=base_theme.photo_shape,
        )
    else:
        theme = base_theme
    clean_font_en = font_en if font_en in ALLOWED_EN_FONTS else "Calibri"
    clean_font_km = font_km if font_km in ALLOWED_KM_FONTS else FONT_KHMER_BODY

    cv_langs = ["km", "en"] if language == "both" else (["en"] if language == "en" else ["km"])
    # Coordinated sequential dual-language pipeline so Khmer & English CVs align 1-to-1!
    raw_blob = f"{profile.get('job_title', '')} {profile.get('experience_text', '')} {profile.get('summary_text', '')}"
    input_is_khmer = len(re.findall(r"[\u1780-\u17FF]", raw_blob)) >= len(re.findall(r"[A-Za-z]", raw_blob))
    primary_lang = "km" if (input_is_khmer and "km" in cv_langs) or language == "km" else "en"

    by_lang: dict[str, dict[str, Any]] = {}
    primary_cv = await _structure_and_enhance_cv_data(ai, profile, target_lang=primary_lang)
    by_lang[primary_lang] = primary_cv

    need_langs = list(cv_langs)
    if include_cover_letter and "en" not in need_langs:
        need_langs.append("en")
    for lg in need_langs:
        if lg not in by_lang:
            by_lang[lg] = await _translate_structured_cv_json(
                ai,
                primary_cv,
                target_lang=lg,
                role_hint=str(profile.get("job_title") or profile.get("target_role") or ""),
            )

    # Double-guard: omit References when user left blank
    if not str(profile.get("references_text") or "").strip():
        for d in by_lang.values():
            d["references"] = []

    doc = Document()
    if language == "en":
        _configure_docx_english_defaults(doc, font_name=clean_font_en)
    else:
        configure_docx_default_khmer_styles(doc)

    sec = doc.sections[0]
    sec.page_width = Inches(8.27)   # A4 International Standard
    sec.page_height = Inches(11.69)
    sec.top_margin = Inches(0.28)
    sec.bottom_margin = Inches(0.28)
    sec.left_margin = Inches(0.28)
    sec.right_margin = Inches(0.28)

    preview_slides: list[dict[str, Any]] = []
    for idx, lg in enumerate(cv_langs):
        cv_data = by_lang[lg]
        _render_cv_into_doc(
            doc,
            cv=cv_data,
            theme=theme,
            is_km=(lg == "km"),
            photo_bytes=photo_bytes,
            add_leading_page_break=(idx > 0),
            font_en=clean_font_en,
            font_km=clean_font_km,
        )
        lang_tag = "🇰🇭 ភាសាខ្មែរសុទ្ធ" if lg == "km" else "🇬🇧 Pure English"
        preview_slides.append(
            {
                "slide_number": len(preview_slides) + 1,
                "layout_type": "cv_page",
                "title": f"CV — {cv_data['full_name']} ({lang_tag})",
                "subtitle": cv_data["job_title"],
                "bullets": [
                    cv_data["summary"],
                    *[f"{e['role']} ({e['organization']} {e['period']})".strip() for e in cv_data["experiences"][:3]],
                    *[f"{e['degree']} — {e['institution']}".strip(" —") for e in cv_data["education"][:2]],
                    f"{'ជំនាញ' if lg == 'km' else 'Skills'}: {', '.join(cv_data['skills'][:6])}",
                ],
                "callout_text": f"Template: {theme.name_km} • Font: {clean_font_km if lg == 'km' else clean_font_en}" + (" • Smart Portrait PNG" if photo_bytes else ""),
            }
        )

    # Always render Pure English Cover Letter (Canva 2-Col or Novoresume Banner)
    if include_cover_letter and by_lang.get("en"):
        cv_en = by_lang["en"]
        _render_pure_english_cover_letter(
            doc,
            cv_en=cv_en,
            theme=theme,
            photo_bytes=photo_bytes,
            font_en=clean_font_en,
        )
        cl = cv_en.get("cover_letter") or {}
        preview_slides.append(
            {
                "slide_number": len(preview_slides) + 1,
                "layout_type": "cover_letter",
                "title": f"Cover Letter — {cv_en['full_name']} (Pure English)",
                "subtitle": f"{cl.get('recipient_name', 'Hiring Manager')} — {cl.get('company_name', '')}".strip(" —"),
                "bullets": cl.get("paragraphs", [])[:4],
                "callout_text": f"Pure English Standard ({clean_font_en}) • {'Canva 2-Column Sidebar' if theme.layout in ('sidebar_left', 'sidebar_right', 'split_card', 'canva_angled_hero') else 'Novoresume Executive Banner'}",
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
        tables_preserved=len(cv_langs),
        images_preserved=1 if photo_bytes else 0,
        khmer_quality_score=1.0,
        warnings=[],
        summary_km=(
            f"បង្កើត CV ({'ភាសាខ្មែរសុទ្ធ & អង់គ្លេសសុទ្ធ' if language == 'both' else ('ភាសាខ្មែរសុទ្ធ' if language == 'km' else 'ភាសាអង់គ្លេសសុទ្ធ')})"
            + (" + Cover Letter ភាសាអង់គ្លេសសុទ្ធ" if include_cover_letter else "")
            + f" តាមគំរូ {theme.name_km} បានជោគជ័យ! ពុម្ពអក្សរស្អាត ({clean_font_en} / {clean_font_km}) គ្មានលោតសញ្ញា និងតម្រឹមជួរស្មើស្អាត។"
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
            "sidebar_text": f"#{_hex(t.sidebar_text)}",
            "accent_soft": f"#{_hex(t.accent_soft)}",
            "photo_shape": t.photo_shape,
        }
        for t in CV_THEMES.values()
    ]
