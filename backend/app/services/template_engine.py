"""
Professional Khmer Presentation Theme Engine v3.0 PRO
=====================================================
12 World-Class Slide Designs (6 Local Cambodian & Education Standards +
6 International Executive / Keynote / Academic Standards), each with distinct
geometric chrome, cover architecture, and high-contrast Khmer OS typography.
"""

from __future__ import annotations

from dataclasses import dataclass
import io
from typing import Optional

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches

from ..config import TEMPLATES_DIR


@dataclass(frozen=True)
class SlideTheme:
    id: str
    category: str  # "local" | "international"
    chrome_style: str  # "royal_ribbon" | "ministry_crest" | "academic_wave" | "mckinsey_exec" | "keynote_glow" | "swiss_grid"
    name_km: str
    name_en: str
    description_km: str
    bg: tuple[int, int, int]
    surface: tuple[int, int, int]
    primary: tuple[int, int, int]
    secondary: tuple[int, int, int]
    accent: tuple[int, int, int]
    text_dark: tuple[int, int, int]
    text_muted: tuple[int, int, int]
    text_on_primary: tuple[int, int, int]
    border: tuple[int, int, int]
    is_dark: bool = False
    palette: tuple[tuple[int, int, int], ...] = ()


THEMES: dict[str, SlideTheme] = {
    # =========================================================================
    # 🇰🇭 LOCAL CAMBODIA & MODERNIZED KHMER EXECUTIVE STANDARDS (8)
    # =========================================================================
    "khmer_audit_exec": SlideTheme(
        id="khmer_audit_exec",
        category="local",
        chrome_style="audit_slant",
        name_km="🇰🇭 ស្តង់ដារសវនកម្ម-ស្ថាប័ន (Audit Pro)",
        name_en="Khmer Audit Executive",
        description_km="រចនាបថស្ថាប័នរដ្ឋ និងសវនកម្មផ្លូវការ របារខៀវរាជ្យទ្រេតទំនើប + លេខជំពូកខ្មែរ + ក្បាច់ខ្មែរកែច្នៃ",
        bg=(252, 253, 255),
        surface=(255, 255, 255),
        primary=(10, 42, 114),
        secondary=(13, 122, 134),
        accent=(212, 155, 28),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        text_on_primary=(255, 255, 255),
        border=(203, 213, 225),
        palette=((10, 42, 114), (13, 122, 134), (212, 155, 28), (22, 138, 92), (79, 70, 229), (185, 28, 28)),
    ),
    "mohanorkor_modern": SlideTheme(
        id="mohanorkor_modern",
        category="local",
        chrome_style="khmer_modern",
        name_km="🇰🇭 មហានគរកែច្នៃទំនើប (Modern Khmer Art)",
        name_en="Mohanorkor Modern",
        description_km="ក្បាច់ម៉ូតបែបខ្មែរកែច្នៃទំនើបកម្ម (រំដួល ផ្កាឈូក និងពេជ្រអង្គរ) ពណ៌ខៀវជ្រៅ មាស និងបៃតងត្បូង",
        bg=(250, 249, 245),
        surface=(255, 255, 255),
        primary=(24, 34, 76),
        secondary=(196, 142, 24),
        accent=(14, 138, 124),
        text_dark=(20, 28, 48),
        text_muted=(82, 92, 112),
        text_on_primary=(255, 255, 255),
        border=(232, 222, 198),
        palette=((24, 34, 76), (196, 142, 24), (14, 138, 124), (142, 36, 56), (37, 99, 235), (124, 58, 237)),
    ),
    "angkor_royal": SlideTheme(
        id="angkor_royal",
        category="local",
        chrome_style="royal_ribbon",
        name_km="🇰🇭 រាជវង្សអង្គរ (Navy & Gold)",
        name_en="Angkor Royal",
        description_km="ប្រណីត ស្តង់ដារក្រសួង សាកលវិទ្យាល័យ និងបទបង្ហាញផ្លូវការ",
        bg=(248, 250, 252),
        surface=(255, 255, 255),
        primary=(15, 35, 66),
        secondary=(202, 138, 4),
        accent=(13, 148, 136),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        text_on_primary=(255, 255, 255),
        border=(226, 232, 240),
        palette=((15, 35, 66), (202, 138, 4), (13, 148, 136), (37, 99, 235), (124, 58, 237), (225, 29, 72)),
    ),
    "cambodia_ministry": SlideTheme(
        id="cambodia_ministry",
        category="local",
        chrome_style="ministry_crest",
        name_km="🇰🇭 ស្តង់ដារក្រសួង-ស្ថាប័ន (Official)",
        name_en="Cambodia Official",
        description_km="ស្តង់ដារផ្លូវការកម្ពុជា ខៀវរាជ្យ ក្រហម និងមាស សម្រាប់សិក្ខាសាលា និងស្ថាប័នរដ្ឋ",
        bg=(250, 251, 254),
        surface=(255, 255, 255),
        primary=(18, 52, 102),
        secondary=(185, 28, 28),
        accent=(202, 138, 4),
        text_dark=(17, 24, 39),
        text_muted=(75, 85, 99),
        text_on_primary=(255, 255, 255),
        border=(219, 234, 254),
        palette=((18, 52, 102), (185, 28, 28), (202, 138, 4), (15, 118, 110), (37, 99, 235), (127, 29, 29)),
    ),
    "academic_emerald": SlideTheme(
        id="academic_emerald",
        category="local",
        chrome_style="academic_wave",
        name_km="🇰🇭 អប់រំបៃតងស្រស់ (Teaching)",
        name_en="Academic Emerald",
        description_km="ស្រឡះភ្នែក ស័ក្តិសមបំផុតសម្រាប់ស្លាយបង្រៀនគ្រប់កម្រិតថ្នាក់",
        bg=(245, 252, 248),
        surface=(255, 255, 255),
        primary=(6, 78, 59),
        secondary=(217, 119, 6),
        accent=(5, 150, 105),
        text_dark=(17, 24, 39),
        text_muted=(75, 85, 99),
        text_on_primary=(255, 255, 255),
        border=(209, 250, 229),
        palette=((6, 78, 59), (5, 150, 105), (217, 119, 6), (2, 132, 199), (13, 148, 136), (180, 83, 9)),
    ),
    "crimson_heritage": SlideTheme(
        id="crimson_heritage",
        category="local",
        chrome_style="royal_ribbon",
        name_km="🇰🇭 មរតកក្រហមមាស (Law & Law School)",
        name_en="Crimson Heritage",
        description_km="រឹងមាំ ថ្លៃថ្នូរ សម្រាប់មុខវិជ្ជានីតិសាស្ត្រ ច្បាប់ ប្រវត្តិសាស្ត្រ និងសន្និសីទ",
        bg=(255, 252, 246),
        surface=(255, 255, 255),
        primary=(127, 29, 29),
        secondary=(180, 130, 20),
        accent=(185, 28, 28),
        text_dark=(31, 41, 55),
        text_muted=(107, 114, 128),
        text_on_primary=(255, 255, 255),
        border=(254, 226, 226),
        palette=((127, 29, 29), (180, 130, 20), (30, 58, 138), (15, 118, 110), (153, 27, 27), (109, 40, 217)),
    ),
    "rupp_scholar": SlideTheme(
        id="rupp_scholar",
        category="local",
        chrome_style="academic_wave",
        name_km="🇰🇭 បណ្ឌិតសភា-សាកលវិទ្យាល័យ (Scholar)",
        name_en="University Scholar",
        description_km="រចនាបថសិក្សាស្រាវជ្រាវ បៃតងទឹកសមុទ្រ និងសំរឹទ្ធ សម្រាប់និក្ខេបបទ និងមេរៀនឧត្តមសិក្សា",
        bg=(247, 250, 250),
        surface=(255, 255, 255),
        primary=(15, 76, 92),
        secondary=(180, 83, 9),
        accent=(20, 184, 166),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        text_on_primary=(255, 255, 255),
        border=(204, 251, 241),
        palette=((15, 76, 92), (180, 83, 9), (13, 148, 136), (30, 64, 175), (217, 119, 6), (100, 116, 139)),
    ),
    "mekong_sunrise": SlideTheme(
        id="mekong_sunrise",
        category="local",
        chrome_style="swiss_grid",
        name_km="🇰🇭 មេគង្គទំនើប (Mekong Creative)",
        name_en="Mekong Sunrise",
        description_km="រស់រវើក ទាក់ទាញ សម្រាប់វគ្គបណ្តុះបណ្តាល យុវជន និងការច្នៃប្រឌិតថ្មី",
        bg=(255, 251, 247),
        surface=(255, 255, 255),
        primary=(14, 116, 144),
        secondary=(234, 88, 12),
        accent=(245, 158, 11),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        text_on_primary=(255, 255, 255),
        border=(254, 215, 170),
        palette=((14, 116, 144), (234, 88, 12), (245, 158, 11), (16, 185, 129), (37, 99, 235), (219, 39, 119)),
    ),
    # =========================================================================
    # 🌍 INTERNATIONAL EXECUTIVE, ACADEMIC & KEYNOTE STANDARDS (6)
    # =========================================================================
    "mckinsey_exec": SlideTheme(
        id="mckinsey_exec",
        category="international",
        chrome_style="mckinsey_exec",
        name_km="🌍 McKinsey Executive (អន្តរជាតិ)",
        name_en="McKinsey Consulting",
        description_km="ស្តង់ដារក្រុមហ៊ុនពិគ្រោះយោបល់អន្តរជាតិ សស្អាត ខៀវជ្រៅ ឆ្លាតវៃ និងមានអំណាច",
        bg=(255, 255, 255),
        surface=(248, 250, 252),
        primary=(0, 47, 108),
        secondary=(0, 119, 200),
        accent=(0, 169, 224),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        text_on_primary=(255, 255, 255),
        border=(203, 213, 225),
        palette=((0, 47, 108), (0, 119, 200), (0, 169, 224), (15, 118, 110), (71, 85, 105), (37, 99, 235)),
    ),
    "apple_keynote": SlideTheme(
        id="apple_keynote",
        category="international",
        chrome_style="keynote_glow",
        name_km="🌍 Apple Keynote Dark (ឆាកងងឹត)",
        name_en="Keynote Dark",
        description_km="ប្រណីតបែប TED / Apple Keynote លេចធ្លោខ្លាំងលើ Projector និងអេក្រង់ធំ",
        bg=(11, 17, 32),
        surface=(24, 34, 56),
        primary=(56, 189, 248),
        secondary=(245, 158, 11),
        accent=(167, 139, 250),
        text_dark=(241, 245, 249),
        text_muted=(148, 163, 184),
        text_on_primary=(15, 23, 42),
        border=(51, 65, 85),
        is_dark=True,
        palette=((56, 189, 248), (245, 158, 11), (167, 139, 250), (52, 211, 153), (251, 113, 133), (96, 165, 250)),
    ),
    "harvard_academic": SlideTheme(
        id="harvard_academic",
        category="international",
        chrome_style="mckinsey_exec",
        name_km="🌍 Harvard Academic (សាកលវិទ្យាល័យអន្តរជាតិ)",
        name_en="Harvard Classic",
        description_km="ស្តង់ដារសាកលវិទ្យាល័យលំដាប់ពិភពលោក ក្រហមឈាមជ្រូក ផ្ទៃក្រែមស្អាត អានងាយបំផុត",
        bg=(253, 251, 247),
        surface=(255, 255, 255),
        primary=(165, 28, 48),
        secondary=(30, 41, 59),
        accent=(180, 130, 20),
        text_dark=(24, 24, 27),
        text_muted=(82, 82, 91),
        text_on_primary=(255, 255, 255),
        border=(228, 228, 231),
        palette=((165, 28, 48), (30, 41, 59), (180, 130, 20), (15, 118, 110), (79, 70, 229), (120, 53, 15)),
    ),
    "modern_tech": SlideTheme(
        id="modern_tech",
        category="international",
        chrome_style="keynote_glow",
        name_km="🌍 Silicon Valley Tech (Indigo & Cyan)",
        name_en="Modern Tech",
        description_km="ទាន់សម័យ ឆ្លាតវៃ សម្រាប់ STEM, IT, AI, Data និង Startup Pitch",
        bg=(248, 250, 255),
        surface=(255, 255, 255),
        primary=(49, 46, 129),
        secondary=(8, 145, 178),
        accent=(99, 102, 241),
        text_dark=(15, 23, 42),
        text_muted=(100, 116, 139),
        text_on_primary=(255, 255, 255),
        border=(224, 231, 255),
        palette=((49, 46, 129), (99, 102, 241), (8, 145, 178), (16, 185, 129), (236, 72, 153), (245, 158, 11)),
    ),
    "minimal_nordic": SlideTheme(
        id="minimal_nordic",
        category="international",
        chrome_style="mckinsey_exec",
        name_km="🌍 Nordic Minimal Pro (ស្អាតសាមញ្ញ)",
        name_en="Nordic Minimal",
        description_km="រចនាបថអឺរ៉ុបខាងជើង សស្អាត ទំនើប សម្រាប់របាយការណ៍ប្រចាំខែ និង Pitch Deck",
        bg=(255, 255, 255),
        surface=(248, 250, 252),
        primary=(15, 23, 42),
        secondary=(2, 132, 199),
        accent=(244, 63, 94),
        text_dark=(15, 23, 42),
        text_muted=(100, 116, 139),
        text_on_primary=(255, 255, 255),
        border=(226, 232, 240),
        palette=((15, 23, 42), (2, 132, 199), (16, 185, 129), (244, 63, 94), (245, 158, 11), (139, 92, 246)),
    ),
    "swiss_editorial": SlideTheme(
        id="swiss_editorial",
        category="international",
        chrome_style="swiss_grid",
        name_km="🌍 Swiss Editorial (រចនាបថស្វីស)",
        name_en="Swiss Editorial",
        description_km="ប្លង់ធរណីមាត្រស្អាតដាច់គេ បៃតងព្រៃ និងទឹកក្រូចដីឥដ្ឋ សម្រាប់បទបង្ហាញប្រកបដោយសិល្បៈ",
        bg=(250, 249, 246),
        surface=(255, 255, 255),
        primary=(20, 83, 45),
        secondary=(194, 65, 12),
        accent=(21, 128, 61),
        text_dark=(28, 25, 23),
        text_muted=(87, 83, 78),
        text_on_primary=(255, 255, 255),
        border=(231, 229, 228),
        palette=((20, 83, 45), (194, 65, 12), (180, 83, 9), (15, 118, 110), (30, 58, 138), (120, 53, 15)),
    ),
}

# Alias backwards compatibility
THEMES["dark_keynote"] = THEMES["apple_keynote"]


def get_theme(theme_id: str) -> SlideTheme:
    return THEMES.get(theme_id, THEMES["angkor_royal"])


def list_themes() -> list[dict]:
    items = []
    seen = set()
    for t in THEMES.values():
        if t.id in seen:
            continue
        seen.add(t.id)
        items.append(
            {
                "id": t.id,
                "category": t.category,
                "chrome_style": t.chrome_style,
                "name_km": t.name_km,
                "name_en": t.name_en,
                "description_km": t.description_km,
                "primary": f"#{t.primary[0]:02x}{t.primary[1]:02x}{t.primary[2]:02x}",
                "secondary": f"#{t.secondary[0]:02x}{t.secondary[1]:02x}{t.secondary[2]:02x}",
                "bg": f"#{t.bg[0]:02x}{t.bg[1]:02x}{t.bg[2]:02x}",
                "is_dark": t.is_dark,
            }
        )
    return items


def list_custom_templates() -> list[dict]:
    results = []
    for p in sorted(TEMPLATES_DIR.glob("*.pptx")):
        slide_count = 0
        try:
            prs = Presentation(str(p))
            slide_count = len(prs.slides)
        except Exception:
            pass
        results.append(
            {
                "id": p.stem,
                "filename": p.name,
                "size_kb": round(p.stat().st_size / 1024, 1),
                "slide_count": slide_count,
            }
        )
    return results


def create_base_presentation() -> Presentation:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    return prs


def _to_khmer_digits(n: int) -> str:
    trans = str.maketrans("0123456789", "០១២៣៤៥៦៧៨៩")
    return str(n).translate(trans)


def apply_slide_chrome(
    slide,
    theme: SlideTheme,
    slide_number: int,
    total_slides: int,
    presentation_title: str,
    is_cover: bool = False,
    include_khmer_motifs: bool = True,
) -> list[int]:
    """
    Render distinctive geometric slide chrome + optional Modernized Khmer Ornamental Motifs
    tailored to each theme's `chrome_style`.
    Returns the list of static chrome shape IDs so the animation engine does NOT animate backgrounds.
    """
    from .visual_assets_engine import (
        get_angkor_modern_skyline_png,
        get_khmer_corner_motif_png,
        get_khmer_divider_png,
    )

    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(*(theme.primary if is_cover and not theme.is_dark else theme.bg))

    if is_cover:
        # Left gold/secondary vertical ribbon
        accent_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(0.32), Inches(7.5))
        accent_bar.fill.solid()
        accent_bar.fill.fore_color.rgb = RGBColor(*theme.secondary)
        accent_bar.line.fill.background()

        if theme.chrome_style == "audit_slant":
            # Inspired by user's FSA Internal Audit cover: geometric translucent triangles + Angkor skyline!
            for tx, ty, tw in ((0.4, 1.4, 1.5), (10.6, 0.8, 2.3), (11.2, 3.2, 1.9)):
                tri = slide.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE, Inches(tx), Inches(ty), Inches(tw), Inches(tw))
                tri.fill.solid()
                tri.fill.fore_color.rgb = RGBColor(*theme.secondary)
                tri.line.fill.background()
                _set_shape_alpha(tri, 22000)
            sky = get_angkor_modern_skyline_png(theme.primary, theme.accent)
            slide.shapes.add_picture(io.BytesIO(sky), Inches(0.32), Inches(5.35), width=Inches(13.01), height=Inches(2.15))
        elif theme.chrome_style == "khmer_modern":
            # Modernized Khmer Gold Art cover: double gold framing + Angkor skyline + corner kbach!
            top_gold = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.32), Inches(0), Inches(13.013), Inches(0.14))
            top_gold.fill.solid()
            top_gold.fill.fore_color.rgb = RGBColor(*theme.secondary)
            top_gold.line.fill.background()
            sky = get_angkor_modern_skyline_png(theme.primary, theme.secondary)
            slide.shapes.add_picture(io.BytesIO(sky), Inches(0.32), Inches(5.35), width=Inches(13.01), height=Inches(2.15))
        elif theme.chrome_style == "ministry_crest":
            stripe = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.32), Inches(0), Inches(13.013), Inches(0.14))
            stripe.fill.solid()
            stripe.fill.fore_color.rgb = RGBColor(*theme.accent)
            stripe.line.fill.background()
            diamond = slide.shapes.add_shape(MSO_SHAPE.DIAMOND, Inches(9.9), Inches(1.5), Inches(4.5), Inches(4.5))
            diamond.fill.solid()
            diamond.fill.fore_color.rgb = RGBColor(*theme.accent)
            diamond.line.fill.background()
            _set_shape_alpha(diamond, 22000)
        elif theme.chrome_style == "academic_wave":
            c1 = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(9.3), Inches(-1.2), Inches(5.4), Inches(5.4))
            c1.fill.solid()
            c1.fill.fore_color.rgb = RGBColor(*theme.accent)
            c1.line.fill.background()
            _set_shape_alpha(c1, 24000)
            c2 = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(10.2), Inches(4.2), Inches(4.2), Inches(4.2))
            c2.fill.solid()
            c2.fill.fore_color.rgb = RGBColor(*theme.secondary)
            c2.line.fill.background()
            _set_shape_alpha(c2, 26000)
        elif theme.chrome_style == "mckinsey_exec":
            b1 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(10.2), Inches(0), Inches(3.133), Inches(7.5))
            b1.fill.solid()
            b1.fill.fore_color.rgb = RGBColor(*theme.secondary)
            b1.line.fill.background()
            _set_shape_alpha(b1, 28000)
            b2 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(10.2), Inches(4.8), Inches(3.133), Inches(2.7))
            b2.fill.solid()
            b2.fill.fore_color.rgb = RGBColor(*theme.accent)
            b2.line.fill.background()
            _set_shape_alpha(b2, 35000)
        else:
            panel = slide.shapes.add_shape(MSO_SHAPE.PARALLELOGRAM, Inches(9.4), Inches(-0.5), Inches(4.5), Inches(8.5))
            panel.fill.solid()
            panel.fill.fore_color.rgb = RGBColor(*(theme.surface if theme.is_dark else theme.secondary))
            panel.line.fill.background()
            _set_shape_alpha(panel, 18000 if not theme.is_dark else 65000)

        if include_khmer_motifs:
            gold_c = theme.accent if theme.chrome_style == "audit_slant" else theme.secondary
            tr_png = get_khmer_corner_motif_png(gold_c, (234, 179, 8), corner="top_right")
            slide.shapes.add_picture(io.BytesIO(tr_png), Inches(11.38), Inches(0.14), width=Inches(1.80), height=Inches(1.80))
            div_png = get_khmer_divider_png((255, 255, 255) if not theme.is_dark else theme.primary, (234, 179, 8))
            slide.shapes.add_picture(io.BytesIO(div_png), Inches(0.85), Inches(4.56), width=Inches(4.3), height=Inches(0.30))

        return [int(sh.shape_id) for sh in slide.shapes]

    from ..core.openxml_khmer import set_pptx_text

    if theme.chrome_style == "audit_slant":
        # Authentic FSA Cambodian Institutional Slanted Top Header + Slanted Navy Footer!
        top_banner = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.55), Inches(0), Inches(11.783), Inches(1.06))
        top_banner.fill.solid()
        top_banner.fill.fore_color.rgb = RGBColor(*theme.primary)
        top_banner.line.fill.background()

        sub_rail = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.82), Inches(0.96), Inches(11.45), Inches(0.16))
        sub_rail.fill.solid()
        sub_rail.fill.fore_color.rgb = RGBColor(*theme.secondary)
        sub_rail.line.fill.background()

        sec_badge = slide.shapes.add_shape(MSO_SHAPE.PARALLELOGRAM, Inches(0.45), Inches(0), Inches(1.22), Inches(1.12))
        sec_badge.fill.solid()
        sec_badge.fill.fore_color.rgb = RGBColor(*theme.secondary)
        sec_badge.line.fill.background()
        sec_badge.text_frame.vertical_anchor = 3  # MIDDLE
        set_pptx_text(
            sec_badge.text_frame,
            _to_khmer_digits(slide_number),
            is_heading=True,
            size_pt=22,
            color_rgb=(255, 255, 255),
            alignment=PP_ALIGN.CENTER,
            line_spacing=1.0,
        )

        # Bottom slanted institutional navy bar
        bot_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(7.04), Inches(11.30), Inches(0.46))
        bot_bar.fill.solid()
        bot_bar.fill.fore_color.rgb = RGBColor(*theme.primary)
        bot_bar.line.fill.background()

        bot_slant = slide.shapes.add_shape(MSO_SHAPE.PARALLELOGRAM, Inches(11.35), Inches(7.04), Inches(1.25), Inches(0.46))
        bot_slant.fill.solid()
        bot_slant.fill.fore_color.rgb = RGBColor(*theme.secondary)
        bot_slant.line.fill.background()

        ft_box = slide.shapes.add_textbox(Inches(0.45), Inches(7.09), Inches(10.5), Inches(0.32))
        set_pptx_text(
            ft_box.text_frame,
            presentation_title[:95],
            is_heading=False,
            size_pt=10.5,
            color_rgb=(255, 255, 255),
            line_spacing=1.0,
        )

        num_box = slide.shapes.add_textbox(Inches(12.60), Inches(7.08), Inches(0.65), Inches(0.34))
        set_pptx_text(
            num_box.text_frame,
            f"{slide_number}",
            is_heading=False,
            size_pt=12.0,
            bold=True,
            color_rgb=theme.primary,
            alignment=PP_ALIGN.CENTER,
            line_spacing=1.0,
        )
    else:
        # Standard Crisp Modern Top Bar + Dynamic Progress Track + Clean Footer
        top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.09))
        top_bar.fill.solid()
        top_bar.fill.fore_color.rgb = RGBColor(*theme.primary)
        top_bar.line.fill.background()

        prog_w = max(0.4, 13.333 * (slide_number / max(total_slides, 1)))
        prog = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0.09), Inches(prog_w), Inches(0.045))
        prog.fill.solid()
        prog.fill.fore_color.rgb = RGBColor(*theme.secondary)
        prog.line.fill.background()

        footer_line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.55), Inches(7.00), Inches(12.233), Inches(0.015))
        footer_line.fill.solid()
        footer_line.fill.fore_color.rgb = RGBColor(*theme.border)
        footer_line.line.fill.background()

        ft_box = slide.shapes.add_textbox(Inches(0.55), Inches(7.04), Inches(9.8), Inches(0.34))
        set_pptx_text(
            ft_box.text_frame,
            presentation_title[:95],
            is_heading=False,
            size_pt=10.0,
            color_rgb=theme.text_muted,
            line_spacing=1.1,
        )

        num_pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(11.78), Inches(7.05), Inches(1.00), Inches(0.32))
        num_pill.fill.solid()
        num_pill.fill.fore_color.rgb = RGBColor(*theme.primary)
        num_pill.line.fill.background()
        try:
            num_pill.adjustments[0] = 0.25
        except Exception:
            pass
        num_pill.text_frame.vertical_anchor = 3  # MIDDLE
        set_pptx_text(
            num_pill.text_frame,
            f"{slide_number} / {total_slides}",
            is_heading=False,
            size_pt=10.0,
            bold=True,
            color_rgb=theme.text_on_primary,
            alignment=PP_ALIGN.CENTER,
            line_spacing=1.0,
        )

    # Subtle Modernized Khmer Corner Filigree (`ក្បាច់ខ្មែរកែច្នៃទំនើប`) on content slides
    if include_khmer_motifs:
        gold_c = theme.accent if theme.chrome_style == "audit_slant" else theme.secondary
        br_png = get_khmer_corner_motif_png(theme.primary, gold_c, corner="bottom_right")
        slide.shapes.add_picture(io.BytesIO(br_png), Inches(12.46), Inches(6.14), width=Inches(0.80), height=Inches(0.80))
        if theme.chrome_style == "khmer_modern":
            tl_png = get_khmer_corner_motif_png(theme.primary, gold_c, corner="top_left")
            slide.shapes.add_picture(io.BytesIO(tl_png), Inches(0.06), Inches(0.14), width=Inches(0.68), height=Inches(0.68))

    return [int(sh.shape_id) for sh in slide.shapes]


def _set_shape_alpha(shape, alpha_val: int) -> None:
    from pptx.oxml.ns import qn
    from pptx.oxml.xmlchemy import OxmlElement

    spPr = shape._element.spPr
    solidFill = spPr.find(qn("a:solidFill"))
    if solidFill is not None and len(solidFill):
        color_el = solidFill[0]
        alpha = color_el.find(qn("a:alpha"))
        if alpha is None:
            alpha = OxmlElement("a:alpha")
            color_el.append(alpha)
        alpha.set("val", str(alpha_val))
