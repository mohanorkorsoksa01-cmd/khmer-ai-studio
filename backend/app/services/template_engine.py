"""
Professional Khmer Presentation Theme Engine v5.0 PRO MAX
=========================================================
80 Ultra-Modern 2025/2026 Slide Designs (36 Local Cambodian Modernized Standards +
44 International Executive / Keynote / Academic Standards), across 16 distinct
geometric chrome architectures, cover layouts, and high-contrast Khmer OS typography.
"""

from __future__ import annotations

from dataclasses import dataclass
from functools import lru_cache
import io
import math
from typing import Optional

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

from ..config import TEMPLATES_DIR


@dataclass(frozen=True, kw_only=True)
class SlideTheme:
    id: str
    category: str  # "local" | "international"
    chrome_style: str  # "royal_ribbon" | "ministry_crest" | "academic_wave" | "mckinsey_exec" | "keynote_glow" | "swiss_grid"
    name_km: str
    name_en: str
    description_km: str = ""
    bg: tuple[int, int, int]
    surface: tuple[int, int, int]
    primary: tuple[int, int, int]
    secondary: tuple[int, int, int]
    accent: tuple[int, int, int]
    text_dark: tuple[int, int, int]
    text_muted: tuple[int, int, int]
    text_on_primary: tuple[int, int, int] = (255, 255, 255)
    border: tuple[int, int, int]
    is_dark: bool = False
    palette: tuple[tuple[int, int, int], ...] = ()

    def __post_init__(self) -> None:
        if not self.description_km:
            object.__setattr__(self, "description_km", f"{self.name_km} — {self.name_en} (2026 Modern)")
        lum = 0.299 * self.primary[0] + 0.587 * self.primary[1] + 0.114 * self.primary[2]
        if self.text_on_primary == (255, 255, 255) and lum > 185:
            object.__setattr__(self, "text_on_primary", (15, 23, 42))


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
    "bayon_sandstone": SlideTheme(
        id="bayon_sandstone",
        category="local",
        chrome_style="minimal_frame",
        name_km="🇰🇭 បាយ័នស៊ីវិល័យ (Bayon Sandstone)",
        name_en="Bayon Sandstone",
        description_km="រចនាបថស្ថាបត្យកម្មថ្មភក់ទំនើប ផ្ទៃស្អាតស្រឡះ ស័ក្តិសមសម្រាប់សិក្ខាសាលា និងបង្រៀនឧត្តមសិក្សា",
        bg=(251, 249, 245),
        surface=(255, 255, 255),
        primary=(55, 48, 42),
        secondary=(180, 125, 44),
        accent=(15, 118, 110),
        text_dark=(28, 25, 23),
        text_muted=(100, 92, 84),
        text_on_primary=(255, 255, 255),
        border=(231, 224, 214),
        palette=((55, 48, 42), (180, 125, 44), (15, 118, 110), (30, 58, 138), (154, 52, 18), (71, 85, 105)),
    ),
    "chaktomuk_navy": SlideTheme(
        id="chaktomuk_navy",
        category="local",
        chrome_style="editorial_band",
        name_km="🇰🇭 ចតុមុខនាយកប្រតិបត្តិ (Chaktomuk Pro)",
        name_en="Chaktomuk Executive",
        description_km="រចនាបថរបាយការណ៍នាយកប្រតិបត្តិទំនើប ខៀវសមុទ្រជ្រៅ និងមាសស្រាល អានងាយដាច់គេ",
        bg=(248, 250, 253),
        surface=(255, 255, 255),
        primary=(13, 41, 86),
        secondary=(2, 132, 199),
        accent=(202, 138, 4),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        text_on_primary=(255, 255, 255),
        border=(214, 226, 240),
        palette=((13, 41, 86), (2, 132, 199), (202, 138, 4), (13, 148, 136), (79, 70, 229), (180, 83, 9)),
    ),
    "romduol_ivory": SlideTheme(
        id="romduol_ivory",
        category="local",
        chrome_style="khmer_modern",
        name_km="🇰🇭 រំដួលមាសទំនើប (Romduol Ivory)",
        name_en="Romduol Modern Ivory",
        description_km="ក្បាច់ផ្ការំដួលកែច្នៃទំនើបកម្មលើផ្ទៃក្រែមមាស ថ្លៃថ្នូរ សម្រាប់កម្មវិធីជាតិ និងសាកលវិទ្យាល័យ",
        bg=(254, 252, 246),
        surface=(255, 255, 255),
        primary=(68, 36, 18),
        secondary=(194, 138, 24),
        accent=(14, 116, 144),
        text_dark=(36, 24, 18),
        text_muted=(110, 92, 76),
        text_on_primary=(255, 255, 255),
        border=(238, 226, 196),
        palette=((68, 36, 18), (194, 138, 24), (14, 116, 144), (153, 27, 27), (21, 128, 61), (30, 58, 138)),
    ),
    "phnom_penh_fintech": SlideTheme(
        id="phnom_penh_fintech",
        category="local",
        chrome_style="split_ribbon",
        name_km="🇰🇭 ភ្នំពេញហិរញ្ញវត្ថុ (PP Fintech)",
        name_en="Phnom Penh Fintech",
        description_km="ទាន់សម័យបំផុតសម្រាប់ធនាគារ ហិរញ្ញវត្ថុ គណនេយ្យ សវនកម្ម និងសេដ្ឋកិច្ចឌីជីថល",
        bg=(246, 251, 252),
        surface=(255, 255, 255),
        primary=(8, 51, 68),
        secondary=(13, 148, 136),
        accent=(245, 158, 11),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        text_on_primary=(255, 255, 255),
        border=(204, 234, 236),
        palette=((8, 51, 68), (13, 148, 136), (245, 158, 11), (37, 99, 235), (16, 185, 129), (79, 70, 229)),
    ),
    "kampot_emerald_pro": SlideTheme(
        id="kampot_emerald_pro",
        category="local",
        chrome_style="academic_wave",
        name_km="🇰🇭 កំពតបៃតងស៊ីជម្រៅ (Deep Jade)",
        name_en="Kampot Deep Jade",
        description_km="ស្រទន់ភ្នែក ទំនើប សម្រាប់ស្លាយបង្រៀន អភិវឌ្ឍន៍ជនបទ សុខាភិបាល និងគោលនយោបាយសាធារណៈ",
        bg=(245, 251, 249),
        surface=(255, 255, 255),
        primary=(17, 94, 89),
        secondary=(217, 119, 6),
        accent=(16, 185, 129),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        text_on_primary=(255, 255, 255),
        border=(204, 238, 228),
        palette=((17, 94, 89), (217, 119, 6), (16, 185, 129), (2, 132, 199), (15, 35, 66), (180, 83, 9)),
    ),
    "preah_vihear_cobalt": SlideTheme(
        id="preah_vihear_cobalt",
        category="local",
        chrome_style="audit_slant",
        name_km="🇰🇭 ព្រះវិហារនីតិសាស្ត្រ (Cobalt Law)",
        name_en="Highland Cobalt Legal",
        description_km="រឹងមាំ ផ្លូវការខ្ពស់ ខៀវកូបាល់-ទឹកប្រាក់-មាស សម្រាប់នីតិសាស្ត្រ តុលាការ និងរដ្ឋបាលសាធារណៈ",
        bg=(249, 251, 255),
        surface=(255, 255, 255),
        primary=(23, 37, 84),
        secondary=(37, 99, 235),
        accent=(202, 138, 4),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        text_on_primary=(255, 255, 255),
        border=(219, 234, 254),
        palette=((23, 37, 84), (37, 99, 235), (202, 138, 4), (13, 148, 136), (127, 29, 29), (79, 70, 229)),
    ),
    "tonle_sap_indigo": SlideTheme(
        id="tonle_sap_indigo",
        category="local",
        chrome_style="split_ribbon",
        name_km="🇰🇭 ទន្លេសាបវិភាគទិន្នន័យ (Data Pro)",
        name_en="Tonle Sap Analytics",
        description_km="ប្លង់ទំនើបសម្រាប់វិភាគទិន្នន័យ វាយតម្លៃគម្រោង KPI Dashboard និងបច្ចេកវិទ្យា",
        bg=(248, 249, 255),
        surface=(255, 255, 255),
        primary=(30, 27, 75),
        secondary=(79, 70, 229),
        accent=(14, 165, 233),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        text_on_primary=(255, 255, 255),
        border=(224, 231, 255),
        palette=((30, 27, 75), (79, 70, 229), (14, 165, 233), (16, 185, 129), (245, 158, 11), (225, 29, 72)),
    ),
    "khmer_midnight_gold": SlideTheme(
        id="khmer_midnight_gold",
        category="local",
        chrome_style="glass_dark",
        name_km="🇰🇭 នគររាត្រីមាស (Angkor Dark Pro)",
        name_en="Angkor Midnight Gold",
        description_km="ឆាកងងឹតប្រណីតខ្មែរទំនើប មាសភ្លឺច្បាស់លេចធ្លោខ្លាំងលើ Projector និងសន្និសីទអន្តរជាតិ",
        bg=(13, 19, 36),
        surface=(23, 33, 56),
        primary=(234, 179, 8),
        secondary=(45, 212, 191),
        accent=(96, 165, 250),
        text_dark=(248, 250, 252),
        text_muted=(160, 174, 196),
        text_on_primary=(15, 23, 42),
        border=(51, 65, 92),
        is_dark=True,
        palette=((234, 179, 8), (45, 212, 191), (96, 165, 250), (251, 113, 133), (167, 139, 250), (52, 211, 153)),
    ),
    "khmer_kampot_pepper": SlideTheme(
        id="khmer_kampot_pepper",
        name_km="កំពត ម្រេចកំពត & ទេសភាពបៃតង",
        name_en="Kampot Lush Pepper & Coastal Emerald",
        category="local",
        chrome_style="corner_accent",
        is_dark=False,
        bg=(247, 251, 248),
        surface=(255, 255, 255),
        primary=(6, 78, 59),
        secondary=(16, 185, 129),
        accent=(217, 119, 6),
        text_dark=(6, 44, 34),
        text_muted=(71, 85, 105),
        border=(209, 250, 229),
        palette=((6, 78, 59), (16, 185, 129), (217, 119, 6), (14, 116, 144), (101, 163, 13), (225, 29, 72)),
    ),
    "khmer_koh_ker_stone": SlideTheme(
        id="khmer_koh_ker_stone",
        name_km="ប្រាសាទកោះកេរ្តិ៍ & ថ្មភក់",
        name_en="Koh Ker Pyramid & Sandstone Heritage",
        category="local",
        chrome_style="ribbon_footer",
        is_dark=False,
        bg=(252, 249, 244),
        surface=(255, 255, 255),
        primary=(120, 53, 15),
        secondary=(180, 83, 9),
        accent=(14, 116, 144),
        text_dark=(41, 28, 17),
        text_muted=(87, 83, 78),
        border=(231, 220, 204),
        palette=((120, 53, 15), (180, 83, 9), (14, 116, 144), (21, 128, 61), (109, 40, 217), (190, 18, 60)),
    ),
    "khmer_phnom_penh_skyline": SlideTheme(
        id="khmer_phnom_penh_skyline",
        name_km="ភ្នំពេញ មជ្ឈមណ្ឌលហិរញ្ញវត្ថុ",
        name_en="Phnom Penh Financial District",
        category="local",
        chrome_style="dual_bar",
        is_dark=False,
        bg=(246, 249, 255),
        surface=(255, 255, 255),
        primary=(15, 23, 42),
        secondary=(37, 99, 235),
        accent=(234, 179, 8),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        border=(203, 213, 225),
        palette=((15, 23, 42), (37, 99, 235), (234, 179, 8), (13, 148, 136), (124, 58, 237), (225, 29, 72)),
    ),
    "khmer_tonle_sap_blue": SlideTheme(
        id="khmer_tonle_sap_blue",
        name_km="បឹងទន្លេសាប ទឹកខៀវស្រស់",
        name_en="Tonle Sap Horizon Azure",
        category="local",
        chrome_style="slidesgo_wave",
        is_dark=False,
        bg=(240, 249, 255),
        surface=(255, 255, 255),
        primary=(3, 105, 161),
        secondary=(2, 132, 199),
        accent=(245, 158, 11),
        text_dark=(12, 74, 110),
        text_muted=(71, 85, 105),
        border=(186, 230, 253),
        palette=((3, 105, 161), (2, 132, 199), (245, 158, 11), (16, 185, 129), (99, 102, 241), (239, 68, 68)),
    ),
    "khmer_preah_vihear_cliff": SlideTheme(
        id="khmer_preah_vihear_cliff",
        name_km="ព្រះវិហារ កំពូលភ្នំអធិបតេយ្យ",
        name_en="Preah Vihear Sovereign Summit",
        category="local",
        chrome_style="corner_accent",
        is_dark=False,
        bg=(248, 250, 252),
        surface=(255, 255, 255),
        primary=(30, 41, 59),
        secondary=(202, 138, 4),
        accent=(185, 28, 28),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        border=(226, 232, 240),
        palette=((30, 41, 59), (202, 138, 4), (185, 28, 28), (15, 118, 110), (67, 56, 202), (161, 98, 7)),
    ),
    "khmer_mekong_sunset": SlideTheme(
        id="khmer_mekong_sunset",
        name_km="មេគង្គ ថ្ងៃលិចមាស",
        name_en="Mekong Sunset Crimson & Gold",
        category="local",
        chrome_style="canva_arch",
        is_dark=False,
        bg=(255, 248, 245),
        surface=(255, 255, 255),
        primary=(153, 27, 27),
        secondary=(217, 119, 6),
        accent=(30, 58, 138),
        text_dark=(69, 10, 10),
        text_muted=(87, 83, 78),
        border=(254, 215, 170),
        palette=((153, 27, 27), (217, 119, 6), (30, 58, 138), (13, 148, 136), (124, 58, 237), (180, 83, 9)),
    ),
    "khmer_banteay_srei_rose": SlideTheme(
        id="khmer_banteay_srei_rose",
        name_km="បន្ទាយស្រី ផ្កាថ្មពណ៌ផ្កាឈូក",
        name_en="Banteay Srei Carved Rose Quartz",
        category="local",
        chrome_style="canva_arch",
        is_dark=False,
        bg=(255, 245, 247),
        surface=(255, 255, 255),
        primary=(159, 18, 57),
        secondary=(225, 29, 72),
        accent=(180, 83, 9),
        text_dark=(76, 5, 25),
        text_muted=(100, 116, 139),
        border=(254, 205, 211),
        palette=((159, 18, 57), (225, 29, 72), (180, 83, 9), (124, 58, 237), (13, 148, 136), (29, 78, 216)),
    ),
    "khmer_siem_reap_boutique": SlideTheme(
        id="khmer_siem_reap_boutique",
        name_km="សៀមរាប ប៊ូទិកទំនើប",
        name_en="Siem Reap Modern Boutique Olive",
        category="local",
        chrome_style="dual_bar",
        is_dark=False,
        bg=(250, 250, 245),
        surface=(255, 255, 255),
        primary=(63, 98, 18),
        secondary=(132, 204, 22),
        accent=(180, 83, 9),
        text_dark=(26, 46, 5),
        text_muted=(82, 82, 91),
        border=(217, 249, 157),
        palette=((63, 98, 18), (101, 163, 13), (180, 83, 9), (14, 116, 144), (109, 40, 217), (190, 18, 60)),
    ),
    "khmer_battambang_heritage": SlideTheme(
        id="khmer_battambang_heritage",
        name_km="បាត់ដំបង បេតិកភណ្ឌអាណានិគម",
        name_en="Battambang Heritage Saffron & Brick",
        category="local",
        chrome_style="khmer_modern",
        is_dark=False,
        bg=(254, 251, 243),
        surface=(255, 255, 255),
        primary=(146, 64, 14),
        secondary=(217, 119, 6),
        accent=(21, 94, 117),
        text_dark=(67, 20, 7),
        text_muted=(87, 83, 78),
        border=(253, 230, 138),
        palette=((146, 64, 14), (217, 119, 6), (21, 94, 117), (22, 101, 52), (107, 33, 168), (185, 28, 28)),
    ),
    "khmer_supreme_court_navy": SlideTheme(
        id="khmer_supreme_court_navy",
        name_km="តុលាការកំពូល & នីតិរដ្ឋ",
        name_en="Supreme Court Navy & Brass",
        category="local",
        chrome_style="dual_bar",
        is_dark=False,
        bg=(245, 247, 252),
        surface=(255, 255, 255),
        primary=(15, 32, 68),
        secondary=(180, 130, 24),
        accent=(127, 29, 29),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        border=(203, 213, 225),
        palette=((15, 32, 68), (180, 130, 24), (127, 29, 29), (15, 118, 110), (55, 48, 163), (100, 116, 139)),
    ),
    "khmer_national_audit_pro": SlideTheme(
        id="khmer_national_audit_pro",
        name_km="សវនកម្មជាតិ & អភិបាលកិច្ចល្អ",
        name_en="National Audit & Fiscal Integrity",
        category="local",
        chrome_style="ribbon_footer",
        is_dark=False,
        bg=(244, 248, 247),
        surface=(255, 255, 255),
        primary=(17, 94, 89),
        secondary=(20, 184, 166),
        accent=(217, 119, 6),
        text_dark=(19, 78, 74),
        text_muted=(71, 85, 105),
        border=(204, 251, 241),
        palette=((17, 94, 89), (20, 184, 166), (217, 119, 6), (29, 78, 216), (124, 58, 237), (225, 29, 72)),
    ),
    "khmer_rule_of_law_crimson": SlideTheme(
        id="khmer_rule_of_law_crimson",
        name_km="នីតិសាស្ត្រ ក្រហមហង្ស & មាស",
        name_en="Khmer Jurisprudence Crimson & Gold",
        category="local",
        chrome_style="corner_accent",
        is_dark=False,
        bg=(254, 248, 248),
        surface=(255, 255, 255),
        primary=(136, 19, 55),
        secondary=(202, 138, 4),
        accent=(30, 58, 138),
        text_dark=(69, 10, 10),
        text_muted=(87, 83, 78),
        border=(254, 202, 202),
        palette=((136, 19, 55), (202, 138, 4), (30, 58, 138), (15, 118, 110), (109, 40, 217), (180, 83, 9)),
    ),
    "khmer_nbc_monetary": SlideTheme(
        id="khmer_nbc_monetary",
        name_km="គោលនយោបាយរូបិយវត្ថុ និងធនាគារ",
        name_en="Cambodia Central Monetary Sapphire",
        category="local",
        chrome_style="slideshare_geo",
        is_dark=False,
        bg=(243, 247, 253),
        surface=(255, 255, 255),
        primary=(23, 37, 84),
        secondary=(37, 99, 235),
        accent=(202, 138, 4),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        border=(191, 219, 254),
        palette=((23, 37, 84), (37, 99, 235), (202, 138, 4), (16, 185, 129), (124, 58, 237), (225, 29, 72)),
    ),
    "khmer_tax_customs_steel": SlideTheme(
        id="khmer_tax_customs_steel",
        name_km="ពន្ធដារ និងគយ ទំនើបកម្ម",
        name_en="Fiscal Revenue & Customs Steel",
        category="local",
        chrome_style="dual_bar",
        is_dark=False,
        bg=(248, 250, 252),
        surface=(255, 255, 255),
        primary=(30, 58, 138),
        secondary=(14, 165, 233),
        accent=(234, 88, 12),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        border=(203, 213, 225),
        palette=((30, 58, 138), (14, 165, 233), (234, 88, 12), (22, 163, 74), (109, 40, 217), (190, 18, 60)),
    ),
    "khmer_commerce_trade": SlideTheme(
        id="khmer_commerce_trade",
        name_km="ពាណិជ្ជកម្ម និងទីផ្សារសកល",
        name_en="Khmer Commerce & Global Market",
        category="local",
        chrome_style="slideshare_geo",
        is_dark=False,
        bg=(255, 251, 245),
        surface=(255, 255, 255),
        primary=(194, 65, 12),
        secondary=(249, 115, 22),
        accent=(15, 118, 110),
        text_dark=(67, 20, 7),
        text_muted=(87, 83, 78),
        border=(254, 215, 170),
        palette=((194, 65, 12), (249, 115, 22), (15, 118, 110), (29, 78, 216), (124, 58, 237), (22, 163, 74)),
    ),
    "khmer_education_chalk": SlideTheme(
        id="khmer_education_chalk",
        name_km="គរុកោសល្យ និងក្តារខៀនបៃតង",
        name_en="Khmer Pedagogy Classroom Fresh",
        category="local",
        chrome_style="chalkboard_edu",
        is_dark=False,
        bg=(244, 251, 247),
        surface=(255, 255, 255),
        primary=(20, 83, 45),
        secondary=(34, 197, 94),
        accent=(234, 179, 8),
        text_dark=(5, 46, 22),
        text_muted=(71, 85, 105),
        border=(187, 247, 208),
        palette=((20, 83, 45), (34, 197, 94), (234, 179, 8), (2, 132, 199), (124, 58, 237), (225, 29, 72)),
    ),
    "khmer_diplomatic_corps": SlideTheme(
        id="khmer_diplomatic_corps",
        name_km="ការទូត និងកិច្ចការអន្តរជាតិ",
        name_en="Diplomatic Protocol Burgundy & Pearl",
        category="local",
        chrome_style="corner_accent",
        is_dark=False,
        bg=(253, 250, 249),
        surface=(255, 255, 255),
        primary=(88, 28, 135),
        secondary=(168, 85, 247),
        accent=(202, 138, 4),
        text_dark=(39, 14, 60),
        text_muted=(82, 82, 91),
        border=(233, 213, 255),
        palette=((88, 28, 135), (168, 85, 247), (202, 138, 4), (15, 118, 110), (29, 78, 216), (190, 18, 60)),
    ),
    "khmer_digital_gov_teal": SlideTheme(
        id="khmer_digital_gov_teal",
        name_km="រដ្ឋាភិបាលឌីជីថល កម្ពុជា",
        name_en="Digital Cambodia GovTech Cyber",
        category="local",
        chrome_style="bento_modern",
        is_dark=False,
        bg=(240, 253, 250),
        surface=(255, 255, 255),
        primary=(13, 148, 136),
        secondary=(6, 182, 212),
        accent=(79, 70, 229),
        text_dark=(17, 24, 39),
        text_muted=(75, 85, 99),
        border=(153, 246, 228),
        palette=((13, 148, 136), (6, 182, 212), (79, 70, 229), (245, 158, 11), (225, 29, 72), (22, 163, 74)),
    ),
    "khmer_royal_obsidian_gold": SlideTheme(
        id="khmer_royal_obsidian_gold",
        name_km="រាជរដ្ឋបាល ខ្មៅមាសប្រណីត",
        name_en="Royal Obsidian & 24K Khmer Gold",
        category="local",
        chrome_style="glass_dark",
        is_dark=True,
        bg=(12, 14, 22),
        surface=(24, 28, 42),
        primary=(250, 204, 21),
        secondary=(217, 119, 6),
        accent=(56, 189, 248),
        text_dark=(248, 250, 252),
        text_muted=(186, 196, 214),
        border=(71, 61, 34),
        palette=((250, 204, 21), (245, 158, 11), (56, 189, 248), (52, 211, 153), (192, 132, 252), (251, 113, 133)),
    ),
    "khmer_angkor_indigo_night": SlideTheme(
        id="khmer_angkor_indigo_night",
        name_km="អង្គររាត្រី ស្វាយទឹកប៊ិច & មាស",
        name_en="Angkor Indigo Night Keynote",
        category="local",
        chrome_style="dark_glow",
        is_dark=True,
        bg=(15, 23, 42),
        surface=(30, 41, 59),
        primary=(96, 165, 250),
        secondary=(250, 204, 21),
        accent=(45, 212, 191),
        text_dark=(248, 250, 252),
        text_muted=(148, 163, 184),
        border=(51, 65, 85),
        palette=((96, 165, 250), (250, 204, 21), (45, 212, 191), (167, 139, 250), (251, 113, 133), (52, 211, 153)),
    ),
    # =========================================================================
    # 🌍 INTERNATIONAL EXECUTIVE, ACADEMIC & KEYNOTE 2026 STANDARDS (44)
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
    "tokyo_minimal_coral": SlideTheme(
        id="tokyo_minimal_coral",
        category="international",
        chrome_style="minimal_frame",
        name_km="🌍 Tokyo Minimal Coral (ជប៉ុនទំនើប)",
        name_en="Tokyo Minimal Coral",
        description_km="ស្តង់ដាររចនាជប៉ុន ២០២៦ សស្អាត ស្រឡះភ្នែក ពណ៌ទឹកសមុទ្រជ្រៅលាយក្រហមផ្កាថ្ម",
        bg=(253, 252, 251),
        surface=(255, 255, 255),
        primary=(24, 34, 52),
        secondary=(225, 82, 74),
        accent=(14, 116, 144),
        text_dark=(24, 34, 52),
        text_muted=(100, 112, 128),
        text_on_primary=(255, 255, 255),
        border=(230, 232, 236),
        palette=((24, 34, 52), (225, 82, 74), (14, 116, 144), (217, 119, 6), (22, 163, 74), (79, 70, 229)),
    ),
    "oxford_burgundy_gold": SlideTheme(
        id="oxford_burgundy_gold",
        category="international",
        chrome_style="editorial_band",
        name_km="🌍 Oxford Burgundy Gold (អុកស្វដ)",
        name_en="Oxford Burgundy Gold",
        description_km="ស្តង់ដារសាកលវិទ្យាល័យអង់គ្លេស ខៀវអុកស្វដ ក្រហមប៊ឺហ្គិនឌី និងមាស សម្រាប់មេរៀន និងការការពារនិក្ខេបបទ",
        bg=(252, 250, 247),
        surface=(255, 255, 255),
        primary=(0, 33, 71),
        secondary=(136, 19, 55),
        accent=(196, 142, 24),
        text_dark=(17, 24, 39),
        text_muted=(75, 85, 99),
        text_on_primary=(255, 255, 255),
        border=(226, 222, 214),
        palette=((0, 33, 71), (136, 19, 55), (196, 142, 24), (15, 118, 110), (37, 99, 235), (88, 28, 135)),
    ),
    "singapore_fintech": SlideTheme(
        id="singapore_fintech",
        category="international",
        chrome_style="split_ribbon",
        name_km="🌍 Singapore Fintech Pro (សិង្ហបុរី)",
        name_en="Singapore Fintech Pro",
        description_km="រចនាបថមជ្ឈមណ្ឌលហិរញ្ញវត្ថុអាស៊ី ២០២៦ បៃតងត្បូង-ខៀវជ្រៅ សម្រាប់ធុរកិច្ច សេដ្ឋកិច្ច និងវិនិយោគ",
        bg=(247, 252, 250),
        surface=(255, 255, 255),
        primary=(10, 61, 58),
        secondary=(5, 150, 105),
        accent=(2, 132, 199),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        text_on_primary=(255, 255, 255),
        border=(209, 238, 229),
        palette=((10, 61, 58), (5, 150, 105), (2, 132, 199), (217, 119, 6), (79, 70, 229), (225, 29, 72)),
    ),
    "stanford_crimson_pro": SlideTheme(
        id="stanford_crimson_pro",
        category="international",
        chrome_style="editorial_band",
        name_km="🌍 Stanford Modern (ស្ទែនហ្វដ 2026)",
        name_en="Stanford Modern",
        description_km="រចនាបថសិក្សា និងនវានុវត្តន៍អាមេរិក ក្រហមស្ទែនហ្វដលាយប្រផេះងងឹត ច្បាស់លាស់មានអំណាច",
        bg=(255, 255, 255),
        surface=(250, 250, 249),
        primary=(140, 21, 21),
        secondary=(46, 45, 41),
        accent=(0, 118, 129),
        text_dark=(28, 25, 23),
        text_muted=(87, 83, 78),
        text_on_primary=(255, 255, 255),
        border=(231, 229, 228),
        palette=((140, 21, 21), (0, 118, 129), (46, 45, 41), (180, 130, 20), (37, 99, 235), (21, 128, 61)),
    ),
    "zurich_cobalt_grid": SlideTheme(
        id="zurich_cobalt_grid",
        category="international",
        chrome_style="swiss_grid",
        name_km="🌍 Zurich Cobalt Grid (ហ្ស៊ូរីក)",
        name_en="Zurich Cobalt Grid",
        description_km="ប្រព័ន្ធក្រឡាស្វីសទំនើប ២០២៦ ខៀវកូបាល់ភ្លឺស្អាត សម្រាប់វិភាគទិន្នន័យ ហិរញ្ញវត្ថុ និងវិស្វកម្ម",
        bg=(249, 251, 255),
        surface=(255, 255, 255),
        primary=(29, 78, 216),
        secondary=(15, 23, 42),
        accent=(14, 165, 233),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        text_on_primary=(255, 255, 255),
        border=(219, 234, 254),
        palette=((29, 78, 216), (14, 165, 233), (15, 23, 42), (16, 185, 129), (245, 158, 11), (124, 58, 237)),
    ),
    "paris_editorial_cream": SlideTheme(
        id="paris_editorial_cream",
        category="international",
        chrome_style="minimal_frame",
        name_km="🌍 Paris Editorial Cream (ប៉ារីស)",
        name_en="Paris Editorial Cream",
        description_km="រចនាបថទស្សនាវដ្តីអឺរ៉ុបទំនើប ផ្ទៃក្រែមស្រាល ពណ៌ស្វាយជ្រៅ-មាស ទាក់ទាញភ្នែកបំផុត",
        bg=(252, 249, 245),
        surface=(255, 255, 255),
        primary=(59, 29, 68),
        secondary=(196, 134, 48),
        accent=(15, 118, 110),
        text_dark=(32, 24, 34),
        text_muted=(102, 92, 104),
        text_on_primary=(255, 255, 255),
        border=(234, 226, 220),
        palette=((59, 29, 68), (196, 134, 48), (15, 118, 110), (190, 24, 93), (30, 64, 175), (71, 85, 105)),
    ),
    "graphite_amber_exec": SlideTheme(
        id="graphite_amber_exec",
        category="international",
        chrome_style="split_ribbon",
        name_km="🌍 Graphite Amber Pro (ប្រតិបត្តិ)",
        name_en="Graphite Amber Executive",
        description_km="រចនាបថក្រុមប្រឹក្សាភិបាល ២០២៦ ប្រផេះក្រាហ្វីត-លឿងទុំមាស ថ្លៃថ្នូរ និងម៉ឺងម៉ាត់",
        bg=(249, 250, 251),
        surface=(255, 255, 255),
        primary=(31, 41, 55),
        secondary=(217, 119, 6),
        accent=(14, 116, 144),
        text_dark=(17, 24, 39),
        text_muted=(75, 85, 99),
        text_on_primary=(255, 255, 255),
        border=(229, 231, 235),
        palette=((31, 41, 55), (217, 119, 6), (14, 116, 144), (22, 163, 74), (79, 70, 229), (220, 38, 38)),
    ),
    "obsidian_aurora_dark": SlideTheme(
        id="obsidian_aurora_dark",
        category="international",
        chrome_style="glass_dark",
        name_km="🌍 Obsidian Aurora Dark (2026)",
        name_en="Obsidian Aurora Dark",
        description_km="រចនាបថឆាកងងឹតជំនាន់ថ្មី Linear/Apple 2026 ពន្លឺបៃតង-ស្វាយទំនើប លេចធ្លោដាច់គេ",
        bg=(10, 14, 24),
        surface=(20, 27, 45),
        primary=(52, 211, 153),
        secondary=(129, 140, 248),
        accent=(56, 189, 248),
        text_dark=(248, 250, 252),
        text_muted=(148, 163, 184),
        text_on_primary=(10, 14, 24),
        border=(45, 58, 86),
        is_dark=True,
        palette=((52, 211, 153), (129, 140, 248), (56, 189, 248), (251, 191, 36), (251, 113, 133), (167, 139, 250)),
    ),
    "deloitte_emerald_corp": SlideTheme(
        id="deloitte_emerald_corp",
        name_km="Deloitte សាជីវកម្ម បៃតងខ្មៅ",
        name_en="Deloitte Advisory Emerald & Charcoal",
        category="international",
        chrome_style="dual_bar",
        is_dark=False,
        bg=(248, 250, 252),
        surface=(255, 255, 255),
        primary=(17, 24, 39),
        secondary=(134, 188, 37),
        accent=(0, 124, 176),
        text_dark=(17, 24, 39),
        text_muted=(75, 85, 99),
        border=(209, 213, 219),
        palette=((17, 24, 39), (134, 188, 37), (0, 124, 176), (13, 148, 136), (99, 102, 241), (217, 119, 6)),
    ),
    "pwc_warm_tangerine": SlideTheme(
        id="pwc_warm_tangerine",
        name_km="PwC ប្រឹក្សាយោបល់ ទឹកក្រូចមាស",
        name_en="PwC Executive Warm Tangerine",
        category="international",
        chrome_style="slideshare_geo",
        is_dark=False,
        bg=(255, 250, 247),
        surface=(255, 255, 255),
        primary=(45, 45, 45),
        secondary=(235, 140, 0),
        accent=(208, 74, 2),
        text_dark=(31, 41, 55),
        text_muted=(87, 83, 78),
        border=(254, 215, 170),
        palette=((208, 74, 2), (235, 140, 0), (45, 45, 45), (180, 83, 9), (14, 116, 144), (109, 40, 217)),
    ),
    "ey_bold_yellow_dark": SlideTheme(
        id="ey_bold_yellow_dark",
        name_km="EY សវនកម្មពិភពលោក លឿងខ្មៅ",
        name_en="EY Assurance Carbon & Volt Yellow",
        category="international",
        chrome_style="dark_glow",
        is_dark=True,
        bg=(24, 24, 27),
        surface=(39, 39, 42),
        primary=(255, 230, 0),
        secondary=(250, 204, 21),
        accent=(56, 189, 248),
        text_dark=(250, 250, 250),
        text_muted=(161, 161, 170),
        border=(63, 63, 70),
        palette=((255, 230, 0), (56, 189, 248), (52, 211, 153), (167, 139, 250), (251, 113, 133), (249, 115, 22)),
    ),
    "kpmg_royal_cobalt": SlideTheme(
        id="kpmg_royal_cobalt",
        name_km="KPMG ហិរញ្ញវត្ថុ កូប៉ាល់ខៀវ",
        name_en="KPMG Advisory Cobalt Blue",
        category="international",
        chrome_style="slideshare_geo",
        is_dark=False,
        bg=(244, 247, 254),
        surface=(255, 255, 255),
        primary=(0, 51, 141),
        secondary=(0, 145, 218),
        accent=(109, 32, 119),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        border=(191, 219, 254),
        palette=((0, 51, 141), (0, 145, 218), (109, 32, 119), (0, 163, 161), (217, 119, 6), (225, 29, 72)),
    ),
    "bain_crimson_edge": SlideTheme(
        id="bain_crimson_edge",
        name_km="Bain យុទ្ធសាស្ត្រ ក្រហមឆ្អិន",
        name_en="Bain Strategy Crimson Sharp",
        category="international",
        chrome_style="corner_accent",
        is_dark=False,
        bg=(255, 248, 248),
        surface=(255, 255, 255),
        primary=(204, 0, 0),
        secondary=(30, 41, 59),
        accent=(217, 119, 6),
        text_dark=(17, 24, 39),
        text_muted=(75, 85, 99),
        border=(254, 202, 202),
        palette=((204, 0, 0), (30, 41, 59), (217, 119, 6), (13, 148, 136), (37, 99, 235), (124, 58, 237)),
    ),
    "goldman_institutional": SlideTheme(
        id="goldman_institutional",
        name_km="Goldman ធនាគារវិនិយោគ ស្ងប់ស្ងាត់",
        name_en="Institutional Banking Powder Navy",
        category="international",
        chrome_style="dual_bar",
        is_dark=False,
        bg=(246, 249, 253),
        surface=(255, 255, 255),
        primary=(16, 42, 86),
        secondary=(100, 149, 214),
        accent=(180, 130, 24),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        border=(203, 213, 225),
        palette=((16, 42, 86), (100, 149, 214), (180, 130, 24), (15, 118, 110), (99, 102, 241), (190, 18, 60)),
    ),
    "oxford_academic_crest": SlideTheme(
        id="oxford_academic_crest",
        name_km="Oxford សាកលវិទ្យាល័យ ខៀវជ្រៅ",
        name_en="Oxford Academic Blue & Parchment",
        category="international",
        chrome_style="clean_card_frame",
        is_dark=False,
        bg=(250, 249, 245),
        surface=(255, 255, 255),
        primary=(0, 33, 71),
        secondary=(180, 134, 42),
        accent=(140, 29, 64),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        border=(226, 220, 205),
        palette=((0, 33, 71), (180, 134, 42), (140, 29, 64), (15, 118, 110), (67, 56, 202), (180, 83, 9)),
    ),
    "cambridge_mint_scholar": SlideTheme(
        id="cambridge_mint_scholar",
        name_km="Cambridge ស្រាវជ្រាវ បៃតងមីន",
        name_en="Cambridge Scholar Mint & Slate",
        category="international",
        chrome_style="slidesgo_wave",
        is_dark=False,
        bg=(245, 252, 250),
        surface=(255, 255, 255),
        primary=(17, 94, 89),
        secondary=(16, 185, 129),
        accent=(30, 58, 138),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        border=(167, 243, 208),
        palette=((17, 94, 89), (16, 185, 129), (30, 58, 138), (217, 119, 6), (124, 58, 237), (225, 29, 72)),
    ),
    "mit_media_cyber": SlideTheme(
        id="mit_media_cyber",
        name_km="MIT បច្ចេកវិទ្យា & នវានុវត្តន៍",
        name_en="MIT Media Neon Charcoal",
        category="international",
        chrome_style="glass_dark",
        is_dark=True,
        bg=(15, 17, 23),
        surface=(28, 32, 44),
        primary=(244, 63, 94),
        secondary=(56, 189, 248),
        accent=(168, 85, 247),
        text_dark=(248, 250, 252),
        text_muted=(148, 163, 184),
        border=(51, 65, 85),
        palette=((244, 63, 94), (56, 189, 248), (168, 85, 247), (52, 211, 153), (250, 204, 21), (96, 165, 250)),
    ),
    "stanford_cardinal_modern": SlideTheme(
        id="stanford_cardinal_modern",
        name_km="Stanford ស្រាវជ្រាវ ក្រហមឆើត",
        name_en="Stanford Cardinal & Cool Gray",
        category="international",
        chrome_style="chalkboard_edu",
        is_dark=False,
        bg=(250, 250, 250),
        surface=(255, 255, 255),
        primary=(140, 21, 21),
        secondary=(23, 94, 84),
        accent=(217, 119, 6),
        text_dark=(24, 24, 27),
        text_muted=(82, 82, 91),
        border=(228, 228, 231),
        palette=((140, 21, 21), (23, 94, 84), (217, 119, 6), (29, 78, 216), (109, 40, 217), (55, 65, 81)),
    ),
    "yale_law_review": SlideTheme(
        id="yale_law_review",
        name_km="Yale ច្បាប់ & គតិយុត្តសកល",
        name_en="Yale Law Review Ivory & Blue",
        category="international",
        chrome_style="dual_bar",
        is_dark=False,
        bg=(249, 249, 247),
        surface=(255, 255, 255),
        primary=(0, 53, 107),
        secondary=(40, 109, 192),
        accent=(180, 83, 9),
        text_dark=(20, 24, 30),
        text_muted=(75, 85, 99),
        border=(214, 219, 226),
        palette=((0, 53, 107), (40, 109, 192), (180, 83, 9), (15, 118, 110), (136, 19, 55), (109, 40, 217)),
    ),
    "apple_titanium_pro": SlideTheme(
        id="apple_titanium_pro",
        name_km="Apple Titanium បង្ហាញផលិតផល",
        name_en="Titanium Natural Gray Keynote",
        category="international",
        chrome_style="dark_glow",
        is_dark=True,
        bg=(18, 18, 20),
        surface=(32, 33, 36),
        primary=(229, 229, 234),
        secondary=(10, 132, 255),
        accent=(48, 209, 88),
        text_dark=(245, 245, 247),
        text_muted=(152, 152, 157),
        border=(58, 58, 60),
        palette=((10, 132, 255), (48, 209, 88), (255, 159, 10), (191, 90, 242), (255, 69, 58), (100, 210, 255)),
    ),
    "stripe_fintech_gradient": SlideTheme(
        id="stripe_fintech_gradient",
        name_km="Stripe ហិរញ្ញវត្ថុបច្ចេកវិទ្យា",
        name_en="Stripe Fintech Indigo & Cyan",
        category="international",
        chrome_style="gradient_accent",
        is_dark=False,
        bg=(247, 249, 255),
        surface=(255, 255, 255),
        primary=(99, 91, 255),
        secondary=(0, 212, 255),
        accent=(10, 37, 64),
        text_dark=(10, 37, 64),
        text_muted=(66, 84, 102),
        border=(207, 215, 255),
        palette=((99, 91, 255), (0, 212, 255), (10, 37, 64), (16, 185, 129), (245, 158, 11), (244, 63, 94)),
    ),
    "notion_editorial_clean": SlideTheme(
        id="notion_editorial_clean",
        name_km="Notion ស្អាតស្អំ បែបឯកសារ",
        name_en="Notion Warm Paper Minimalist",
        category="international",
        chrome_style="clean_card_frame",
        is_dark=False,
        bg=(255, 255, 255),
        surface=(251, 251, 250),
        primary=(47, 52, 55),
        secondary=(155, 154, 151),
        accent=(225, 98, 89),
        text_dark=(30, 34, 38),
        text_muted=(107, 114, 128),
        border=(231, 231, 229),
        palette=((47, 52, 55), (225, 98, 89), (35, 131, 226), (15, 123, 108), (144, 101, 176), (217, 115, 13)),
    ),
    "linear_midnight_violet": SlideTheme(
        id="linear_midnight_violet",
        name_km="Linear អនាគត ស្វាយយប់ជ្រៅ",
        name_en="Linear Deep Violet SaaS Dark",
        category="international",
        chrome_style="glass_dark",
        is_dark=True,
        bg=(9, 10, 17),
        surface=(21, 23, 36),
        primary=(139, 92, 246),
        secondary=(56, 189, 248),
        accent=(236, 72, 153),
        text_dark=(248, 250, 252),
        text_muted=(148, 163, 184),
        border=(49, 46, 129),
        palette=((139, 92, 246), (56, 189, 248), (236, 72, 153), (52, 211, 153), (251, 191, 36), (129, 140, 248)),
    ),
    "vercel_monochrome_sharp": SlideTheme(
        id="vercel_monochrome_sharp",
        name_km="Vercel ស-ខ្មៅ ទំនើបដាច់ខាត",
        name_en="Vercel High-Contrast Monochrome",
        category="international",
        chrome_style="bento_modern",
        is_dark=False,
        bg=(250, 250, 250),
        surface=(255, 255, 255),
        primary=(0, 0, 0),
        secondary=(0, 112, 243),
        accent=(255, 0, 128),
        text_dark=(17, 17, 17),
        text_muted=(102, 102, 102),
        border=(229, 229, 229),
        palette=((0, 0, 0), (0, 112, 243), (255, 0, 128), (16, 185, 129), (121, 40, 202), (245, 166, 35)),
    ),
    "bloomberg_terminal_amber": SlideTheme(
        id="bloomberg_terminal_amber",
        name_km="Bloomberg ទិន្នន័យសេដ្ឋកិច្ច ទឹកក្រូច",
        name_en="Terminal Data Dark & Amber",
        category="international",
        chrome_style="dark_glow",
        is_dark=True,
        bg=(11, 15, 20),
        surface=(22, 29, 39),
        primary=(251, 146, 60),
        secondary=(34, 211, 238),
        accent=(74, 222, 128),
        text_dark=(241, 245, 249),
        text_muted=(148, 163, 184),
        border=(51, 65, 85),
        palette=((251, 146, 60), (34, 211, 238), (74, 222, 128), (248, 113, 113), (167, 139, 250), (250, 204, 21)),
    ),
    "economist_editorial_red": SlideTheme(
        id="economist_editorial_red",
        name_km="Economist វិភាគសេដ្ឋកិច្ច ក្រហម",
        name_en="Economist Editorial Crimson & Sand",
        category="international",
        chrome_style="ribbon_footer",
        is_dark=False,
        bg=(252, 249, 246),
        surface=(255, 255, 255),
        primary=(227, 18, 11),
        secondary=(18, 57, 91),
        accent=(13, 148, 136),
        text_dark=(17, 24, 39),
        text_muted=(75, 85, 99),
        border=(229, 231, 235),
        palette=((227, 18, 11), (18, 57, 91), (13, 148, 136), (217, 119, 6), (109, 40, 217), (55, 65, 81)),
    ),
    "ft_salmon_financial": SlideTheme(
        id="ft_salmon_financial",
        name_km="Financial Times ព័ត៌មានហិរញ្ញវត្ថុ",
        name_en="Financial Press Warm Salmon & Teal",
        category="international",
        chrome_style="clean_card_frame",
        is_dark=False,
        bg=(255, 241, 229),
        surface=(255, 250, 246),
        primary=(13, 118, 128),
        secondary=(153, 15, 61),
        accent=(38, 42, 51),
        text_dark=(38, 42, 51),
        text_muted=(102, 96, 90),
        border=(230, 208, 190),
        palette=((13, 118, 128), (153, 15, 61), (38, 42, 51), (204, 121, 0), (89, 51, 128), (29, 112, 184)),
    ),
    "un_diplomatic_azure": SlideTheme(
        id="un_diplomatic_azure",
        name_km="អង្គការសហប្រជាជាតិ ខៀវសន្តិភាព",
        name_en="UN Global Policy Azure Blue",
        category="international",
        chrome_style="corner_accent",
        is_dark=False,
        bg=(243, 249, 255),
        surface=(255, 255, 255),
        primary=(0, 158, 219),
        secondary=(15, 76, 129),
        accent=(217, 119, 6),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        border=(186, 230, 253),
        palette=((0, 158, 219), (15, 76, 129), (217, 119, 6), (16, 185, 129), (124, 58, 237), (225, 29, 72)),
    ),
    "worldbank_development": SlideTheme(
        id="worldbank_development",
        name_km="ធនាគារពិភពលោក អភិវឌ្ឍន៍សកល",
        name_en="World Development Deep Blue & Cyan",
        category="international",
        chrome_style="dual_bar",
        is_dark=False,
        bg=(245, 248, 252),
        surface=(255, 255, 255),
        primary=(0, 34, 68),
        secondary=(0, 159, 218),
        accent=(240, 171, 0),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        border=(203, 213, 225),
        palette=((0, 34, 68), (0, 159, 218), (240, 171, 0), (16, 185, 129), (124, 58, 237), (225, 29, 72)),
    ),
    "imf_macro_slate": SlideTheme(
        id="imf_macro_slate",
        name_km="IMF ម៉ាក្រូសេដ្ឋកិច្ច ស្តង់ដា",
        name_en="Macroeconomic Report Slate Blue",
        category="international",
        chrome_style="ribbon_footer",
        is_dark=False,
        bg=(247, 249, 252),
        surface=(255, 255, 255),
        primary=(27, 54, 93),
        secondary=(0, 119, 200),
        accent=(217, 119, 6),
        text_dark=(17, 24, 39),
        text_muted=(75, 85, 99),
        border=(209, 213, 219),
        palette=((27, 54, 93), (0, 119, 200), (217, 119, 6), (13, 148, 136), (109, 40, 217), (190, 18, 60)),
    ),
    "swiss_grid_bauhaus": SlideTheme(
        id="swiss_grid_bauhaus",
        name_km="ស្វ៊ីស ក្រាហ្វិកធរណីមាត្រ",
        name_en="Swiss Bauhaus Geometric Modern",
        category="international",
        chrome_style="bauhaus_bold",
        is_dark=False,
        bg=(250, 250, 248),
        surface=(255, 255, 255),
        primary=(220, 38, 38),
        secondary=(29, 78, 216),
        accent=(234, 179, 8),
        text_dark=(17, 24, 39),
        text_muted=(75, 85, 99),
        border=(229, 231, 235),
        palette=((220, 38, 38), (29, 78, 216), (234, 179, 8), (17, 24, 39), (13, 148, 136), (124, 58, 237)),
    ),
    "nordic_minimal_pine": SlideTheme(
        id="nordic_minimal_pine",
        name_km="ស្កែនឌីណាវី បៃតងស្រល់",
        name_en="Nordic Pine Minimalist Light",
        category="international",
        chrome_style="clean_card_frame",
        is_dark=False,
        bg=(246, 248, 246),
        surface=(255, 255, 255),
        primary=(27, 67, 50),
        secondary=(64, 145, 108),
        accent=(217, 119, 6),
        text_dark=(8, 28, 21),
        text_muted=(82, 95, 88),
        border=(216, 243, 220),
        palette=((27, 67, 50), (64, 145, 108), (217, 119, 6), (29, 78, 216), (124, 58, 237), (190, 18, 60)),
    ),
    "kyoto_matcha_zen": SlideTheme(
        id="kyoto_matcha_zen",
        name_km="ក្យូតូ តែបៃតងស្ងប់ស្ងាត់",
        name_en="Kyoto Matcha & Rice Paper Zen",
        category="international",
        chrome_style="canva_arch",
        is_dark=False,
        bg=(250, 249, 244),
        surface=(255, 255, 255),
        primary=(74, 103, 65),
        secondary=(143, 179, 130),
        accent=(180, 83, 9),
        text_dark=(36, 46, 32),
        text_muted=(100, 108, 95),
        border=(221, 229, 214),
        palette=((74, 103, 65), (143, 179, 130), (180, 83, 9), (14, 116, 144), (109, 40, 217), (190, 18, 60)),
    ),
    "seoul_pastel_glass": SlideTheme(
        id="seoul_pastel_glass",
        name_km="សេអ៊ូល ពណ៌ Pastel ទំនើប",
        name_en="Seoul Creative Lavender & Sky",
        category="international",
        chrome_style="canva_arch",
        is_dark=False,
        bg=(248, 247, 255),
        surface=(255, 255, 255),
        primary=(91, 33, 182),
        secondary=(56, 189, 248),
        accent=(244, 114, 182),
        text_dark=(30, 27, 75),
        text_muted=(100, 116, 139),
        border=(221, 214, 254),
        palette=((91, 33, 182), (56, 189, 248), (244, 114, 182), (16, 185, 129), (245, 158, 11), (99, 102, 241)),
    ),
    "singapore_smart_nation": SlideTheme(
        id="singapore_smart_nation",
        name_km="សិង្ហបុរី Smart City ទំនើប",
        name_en="Singapore Smart City Coral & Navy",
        category="international",
        chrome_style="bento_modern",
        is_dark=False,
        bg=(246, 248, 252),
        surface=(255, 255, 255),
        primary=(225, 29, 72),
        secondary=(15, 23, 42),
        accent=(14, 165, 233),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        border=(203, 213, 225),
        palette=((225, 29, 72), (15, 23, 42), (14, 165, 233), (16, 185, 129), (217, 119, 6), (124, 58, 237)),
    ),
    "dubai_platinum_sand": SlideTheme(
        id="dubai_platinum_sand",
        name_km="ឌូបៃ ផ្លាទីន & មាសប្រណីត",
        name_en="Dubai Platinum Dune & Gold",
        category="international",
        chrome_style="corner_accent",
        is_dark=False,
        bg=(252, 250, 246),
        surface=(255, 255, 255),
        primary=(30, 41, 59),
        secondary=(194, 146, 62),
        accent=(14, 116, 144),
        text_dark=(15, 23, 42),
        text_muted=(87, 83, 78),
        border=(231, 220, 198),
        palette=((30, 41, 59), (194, 146, 62), (14, 116, 144), (16, 185, 129), (124, 58, 237), (190, 18, 60)),
    ),
    "ted_stage_crimson_dark": SlideTheme(
        id="ted_stage_crimson_dark",
        name_km="TED វាគ្មិនលើឆាក ខ្មៅក្រហម",
        name_en="TED Stage Dark & Spotlight Red",
        category="international",
        chrome_style="dark_glow",
        is_dark=True,
        bg=(14, 14, 16),
        surface=(28, 28, 32),
        primary=(230, 43, 30),
        secondary=(248, 250, 252),
        accent=(56, 189, 248),
        text_dark=(250, 250, 250),
        text_muted=(161, 161, 170),
        border=(63, 63, 70),
        palette=((230, 43, 30), (56, 189, 248), (52, 211, 153), (250, 204, 21), (167, 139, 250), (249, 115, 22)),
    ),
    "aurora_glass_2026": SlideTheme(
        id="aurora_glass_2026",
        name_km="Aurora 2026 កញ្ចក់ភ្លឺរលោង",
        name_en="Aurora Glassmorphism 2026",
        category="international",
        chrome_style="glass_dark",
        is_dark=True,
        bg=(13, 17, 30),
        surface=(25, 34, 58),
        primary=(45, 212, 191),
        secondary=(129, 140, 248),
        accent=(244, 114, 182),
        text_dark=(248, 250, 252),
        text_muted=(148, 163, 184),
        border=(51, 65, 85),
        palette=((45, 212, 191), (129, 140, 248), (244, 114, 182), (251, 191, 36), (56, 189, 248), (167, 139, 250)),
    ),
    # === v12.4 NEW FLAGSHIP SLIDESGO WAVE / CANVA ARCH / SLIDESHARE GEO / BENTO / CHALKBOARD / BAUHAUS (+16) ===
    "slidesgo_economics_wave": SlideTheme(
        id="slidesgo_economics_wave",
        name_km="Slidesgo សេដ្ឋកិច្ច រលកខៀវមហាសមុទ្រ",
        name_en="Slidesgo Economics Ocean Wave",
        category="international",
        chrome_style="slidesgo_wave",
        is_dark=False,
        bg=(224, 242, 254),
        surface=(255, 255, 255),
        primary=(12, 68, 148),
        secondary=(56, 189, 248),
        accent=(245, 158, 11),
        text_dark=(15, 23, 42),
        text_muted=(51, 65, 85),
        border=(186, 230, 253),
        palette=((12, 68, 148), (56, 189, 248), (245, 158, 11), (16, 185, 129), (99, 102, 241), (225, 29, 72)),
    ),
    "slidesgo_law_crest_wave": SlideTheme(
        id="slidesgo_law_crest_wave",
        name_km="Slidesgo នីតិសាស្ត្រ រលករាជវង្សមាស",
        name_en="Slidesgo Legal Majesty Wave",
        category="local",
        chrome_style="slidesgo_wave",
        is_dark=False,
        bg=(248, 250, 252),
        surface=(255, 255, 255),
        primary=(19, 41, 88),
        secondary=(196, 142, 24),
        accent=(14, 116, 144),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        border=(203, 213, 225),
        palette=((19, 41, 88), (196, 142, 24), (14, 116, 144), (185, 28, 28), (5, 150, 105), (79, 70, 229)),
    ),
    "slidesgo_medical_wave": SlideTheme(
        id="slidesgo_medical_wave",
        name_km="Slidesgo វិទ្យាសាស្ត្រ-សុខាភិបាល រលកមីន",
        name_en="Slidesgo Medical Aqua Wave",
        category="international",
        chrome_style="slidesgo_wave",
        is_dark=False,
        bg=(236, 254, 255),
        surface=(255, 255, 255),
        primary=(14, 116, 144),
        secondary=(16, 185, 129),
        accent=(249, 115, 22),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        border=(165, 243, 252),
        palette=((14, 116, 144), (16, 185, 129), (249, 115, 22), (59, 130, 246), (139, 92, 246), (225, 29, 72)),
    ),
    "slidesgo_botanical_wave": SlideTheme(
        id="slidesgo_botanical_wave",
        name_km="Slidesgo រុក្ខជាតិបៃតងធម្មជាតិ",
        name_en="Slidesgo Botanical Forest Wave",
        category="international",
        chrome_style="slidesgo_wave",
        is_dark=False,
        bg=(240, 253, 244),
        surface=(255, 255, 255),
        primary=(20, 83, 45),
        secondary=(34, 197, 94),
        accent=(217, 119, 6),
        text_dark=(20, 35, 25),
        text_muted=(71, 85, 105),
        border=(187, 247, 208),
        palette=((20, 83, 45), (34, 197, 94), (217, 119, 6), (13, 148, 136), (124, 58, 237), (190, 24, 93)),
    ),
    "canva_terracotta_arch": SlideTheme(
        id="canva_terracotta_arch",
        name_km="Canva 2026 ក្លោងទ្វារដីដុតកក់ក្តៅ",
        name_en="Canva Terracotta Editorial Arch",
        category="international",
        chrome_style="canva_arch",
        is_dark=False,
        bg=(253, 248, 244),
        surface=(255, 255, 255),
        primary=(136, 48, 32),
        secondary=(217, 119, 6),
        accent=(45, 79, 68),
        text_dark=(41, 28, 24),
        text_muted=(108, 88, 82),
        border=(236, 214, 202),
        palette=((136, 48, 32), (217, 119, 6), (45, 79, 68), (180, 83, 9), (14, 116, 144), (91, 33, 182)),
    ),
    "canva_sage_editorial_arch": SlideTheme(
        id="canva_sage_editorial_arch",
        name_km="Canva 2026 បៃតងស្លឹក Sage & Linen",
        name_en="Canva Sage & Warm Linen Arch",
        category="international",
        chrome_style="canva_arch",
        is_dark=False,
        bg=(246, 248, 244),
        surface=(255, 255, 255),
        primary=(45, 79, 68),
        secondary=(132, 169, 140),
        accent=(194, 89, 54),
        text_dark=(28, 35, 32),
        text_muted=(82, 92, 88),
        border=(209, 222, 214),
        palette=((45, 79, 68), (132, 169, 140), (194, 89, 54), (202, 138, 4), (15, 76, 117), (124, 58, 237)),
    ),
    "canva_blush_studio_arch": SlideTheme(
        id="canva_blush_studio_arch",
        name_km="Canva 2026 ផ្កាឈូកស្តង់ដារកាហ្វេ",
        name_en="Canva Blush & Espresso Studio Arch",
        category="international",
        chrome_style="canva_arch",
        is_dark=False,
        bg=(254, 246, 246),
        surface=(255, 255, 255),
        primary=(88, 28, 68),
        secondary=(225, 115, 130),
        accent=(196, 142, 48),
        text_dark=(40, 24, 34),
        text_muted=(105, 82, 92),
        border=(244, 214, 218),
        palette=((88, 28, 68), (225, 115, 130), (196, 142, 48), (13, 122, 134), (79, 70, 229), (21, 128, 61)),
    ),
    "canva_ocean_arch": SlideTheme(
        id="canva_ocean_arch",
        name_km="Canva 2026 ខៀវអណ្តែតទំនើប",
        name_en="Canva Ocean Serenity Arch",
        category="international",
        chrome_style="canva_arch",
        is_dark=False,
        bg=(242, 248, 255),
        surface=(255, 255, 255),
        primary=(15, 76, 117),
        secondary=(50, 130, 184),
        accent=(245, 158, 11),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        border=(198, 222, 244),
        palette=((15, 76, 117), (50, 130, 184), (245, 158, 11), (16, 185, 129), (99, 102, 241), (190, 24, 93)),
    ),
    "slideshare_business_teal": SlideTheme(
        id="slideshare_business_teal",
        name_km="SlideShare ផែនការអាជីវកម្ម ខៀវទឹកសមុទ្រ",
        name_en="SlideShare Business Plan Diagonal Teal",
        category="international",
        chrome_style="slideshare_geo",
        is_dark=False,
        bg=(244, 248, 250),
        surface=(255, 255, 255),
        primary=(4, 95, 135),
        secondary=(14, 154, 182),
        accent=(245, 158, 11),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        border=(203, 213, 225),
        palette=((4, 95, 135), (14, 154, 182), (245, 158, 11), (15, 42, 92), (16, 185, 129), (225, 29, 72)),
    ),
    "slideshare_audit_cobalt": SlideTheme(
        id="slideshare_audit_cobalt",
        name_km="SlideShare សវនកម្ម & អភិបាលកិច្ច ត្រីកោណកូប៉ាល់",
        name_en="SlideShare Executive Audit Cobalt",
        category="local",
        chrome_style="slideshare_geo",
        is_dark=False,
        bg=(245, 247, 252),
        surface=(255, 255, 255),
        primary=(23, 55, 126),
        secondary=(2, 132, 199),
        accent=(217, 119, 6),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        border=(203, 213, 225),
        palette=((23, 55, 126), (2, 132, 199), (217, 119, 6), (5, 150, 105), (124, 58, 237), (185, 28, 28)),
    ),
    "slideshare_finance_gold": SlideTheme(
        id="slideshare_finance_gold",
        name_km="SlideShare ហិរញ្ញវត្ថុ ខ្មៅ-មាសត្រីកោណ",
        name_en="SlideShare Finance Slate & Gold",
        category="international",
        chrome_style="slideshare_geo",
        is_dark=False,
        bg=(248, 249, 250),
        surface=(255, 255, 255),
        primary=(24, 34, 52),
        secondary=(202, 138, 4),
        accent=(14, 116, 144),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        border=(209, 213, 219),
        palette=((24, 34, 52), (202, 138, 4), (14, 116, 144), (16, 185, 129), (185, 28, 28), (79, 70, 229)),
    ),
    "bento_linear_indigo": SlideTheme(
        id="bento_linear_indigo",
        name_km="Pitch Bento 2026 ស្វាយអ៊ីនឌីហ្គោ",
        name_en="Pitch Bento Linear Indigo",
        category="international",
        chrome_style="bento_modern",
        is_dark=False,
        bg=(244, 245, 255),
        surface=(255, 255, 255),
        primary=(55, 48, 163),
        secondary=(79, 70, 229),
        accent=(14, 165, 233),
        text_dark=(30, 27, 75),
        text_muted=(71, 85, 105),
        border=(199, 210, 254),
        palette=((55, 48, 163), (79, 70, 229), (14, 165, 233), (16, 185, 129), (245, 158, 11), (225, 29, 72)),
    ),
    "bento_emerald_saas": SlideTheme(
        id="bento_emerald_saas",
        name_km="Pitch Bento 2026 បៃតងត្បូងបច្ចេកវិទ្យា",
        name_en="Pitch Bento Emerald Tech",
        category="international",
        chrome_style="bento_modern",
        is_dark=False,
        bg=(240, 253, 248),
        surface=(255, 255, 255),
        primary=(6, 78, 59),
        secondary=(16, 185, 129),
        accent=(245, 158, 11),
        text_dark=(15, 23, 42),
        text_muted=(71, 85, 105),
        border=(167, 243, 208),
        palette=((6, 78, 59), (16, 185, 129), (245, 158, 11), (14, 116, 144), (99, 102, 241), (225, 29, 72)),
    ),
    "bento_coral_product": SlideTheme(
        id="bento_coral_product",
        name_km="Pitch Bento 2026 ផ្កាថ្មទាន់សម័យ",
        name_en="Pitch Bento Coral Product",
        category="international",
        chrome_style="bento_modern",
        is_dark=False,
        bg=(255, 245, 246),
        surface=(255, 255, 255),
        primary=(190, 24, 93),
        secondary=(249, 115, 22),
        accent=(14, 165, 233),
        text_dark=(24, 24, 27),
        text_muted=(82, 82, 91),
        border=(253, 205, 211),
        palette=((190, 24, 93), (249, 115, 22), (14, 165, 233), (124, 58, 237), (16, 185, 129), (234, 179, 8)),
    ),
    "chalkboard_classroom_pro": SlideTheme(
        id="chalkboard_classroom_pro",
        name_km="ក្តារខៀនបង្រៀន ស្ដង់ដារសាលារៀន ២០២៦",
        name_en="Classroom Chalkboard Teaching Pro",
        category="local",
        chrome_style="chalkboard_edu",
        is_dark=False,
        bg=(249, 250, 245),
        surface=(255, 255, 255),
        primary=(22, 68, 52),
        secondary=(217, 119, 6),
        accent=(14, 116, 144),
        text_dark=(20, 35, 30),
        text_muted=(71, 85, 105),
        border=(187, 212, 200),
        palette=((22, 68, 52), (217, 119, 6), (14, 116, 144), (185, 28, 28), (79, 70, 229), (22, 163, 74)),
    ),
    "bauhaus_creative_pop": SlideTheme(
        id="bauhaus_creative_pop",
        name_km="Bauhaus ធរណីមាត្រសិល្បៈទំនើប",
        name_en="Bauhaus Geometric Color Pop",
        category="international",
        chrome_style="bauhaus_bold",
        is_dark=False,
        bg=(252, 249, 242),
        surface=(255, 255, 255),
        primary=(24, 34, 72),
        secondary=(225, 65, 55),
        accent=(234, 179, 8),
        text_dark=(24, 24, 27),
        text_muted=(82, 82, 91),
        border=(214, 211, 209),
        palette=((24, 34, 72), (225, 65, 55), (234, 179, 8), (13, 148, 136), (124, 58, 237), (249, 115, 22)),
    ),
}

# Alias backwards compatibility
THEMES["dark_keynote"] = THEMES["apple_keynote"]


def get_theme(theme_id: str) -> SlideTheme:
    return THEMES.get(theme_id, THEMES["angkor_royal"])


def _style_group_for_theme(t: SlideTheme) -> tuple[str, str]:
    st = t.chrome_style
    if st in ("slidesgo_wave", "academic_wave"):
        return ("slidesgo", "Slidesgo")
    if st in ("canva_arch", "clean_card_frame", "minimal_frame", "khmer_modern"):
        return ("canva", "Canva 2026")
    if st in ("slideshare_geo", "audit_slant", "split_ribbon", "corner_accent"):
        return ("slideshare", "SlideShare")
    if st in ("glass_dark", "dark_glow", "keynote_glow"):
        return ("dark_keynote", "Keynote Dark")
    if st in ("bento_modern", "chalkboard_edu", "bauhaus_bold", "swiss_grid", "ribbon_footer", "gradient_accent"):
        return ("bento_edu", "Bento & Edu")
    return ("consulting", "Executive Pro")


def list_themes() -> list[dict]:
    items = []
    seen = set()
    for t in THEMES.values():
        if t.id in seen:
            continue
        seen.add(t.id)
        style_group, source_label = _style_group_for_theme(t)
        items.append(
            {
                "id": t.id,
                "category": t.category,
                "style_group": style_group,
                "source_label": source_label,
                "chrome_style": t.chrome_style,
                "name_km": t.name_km,
                "name_en": t.name_en,
                "description_km": t.description_km,
                "primary": f"#{t.primary[0]:02x}{t.primary[1]:02x}{t.primary[2]:02x}",
                "secondary": f"#{t.secondary[0]:02x}{t.secondary[1]:02x}{t.secondary[2]:02x}",
                "accent": f"#{t.accent[0]:02x}{t.accent[1]:02x}{t.accent[2]:02x}",
                "surface": f"#{t.surface[0]:02x}{t.surface[1]:02x}{t.surface[2]:02x}",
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


@lru_cache(maxsize=64)
def _make_slidesgo_wave_png(
    c_main: tuple[int, int, int],
    c_mid: tuple[int, int, int],
    c_front: tuple[int, int, int],
    mode: str = "bottom_cover",
    w: int = 1600,
    h: int = 340,
) -> bytes:
    """Render smooth multi-layer organic Slidesgo wave PNG with subtle playful dots."""
    im = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)

    if mode == "bottom_cover":
        # Smooth rising wave layers at bottom of cover
        pts_back = []
        pts_front = []
        for x in range(0, w + 16, 16):
            t = x / w
            y1 = int(h * 0.28 + math.sin(t * 2.4 * math.pi + 0.4) * (h * 0.16) + math.cos(t * 1.3 * math.pi) * (h * 0.08))
            y2 = int(h * 0.48 + math.sin(t * 2.1 * math.pi + 1.8) * (h * 0.15) - math.cos(t * 1.8 * math.pi) * (h * 0.06))
            pts_back.append((x, y1))
            pts_front.append((x, y2))
        d.polygon(pts_back + [(w, h), (0, h)], fill=(*c_mid, 215))
        d.polygon(pts_front + [(w, h), (0, h)], fill=(*c_front, 245))
        # Cute Slidesgo doodles along wave crest
        for cx, cy, r, col in ((int(w * 0.12), int(h * 0.62), 14, c_main), (int(w * 0.86), int(h * 0.44), 18, c_main), (int(w * 0.72), int(h * 0.72), 10, c_mid)):
            d.ellipse((cx - r, cy - r, cx + r, cy + r), outline=(*col, 170), width=4)
    else:
        # Smooth hanging top wave header for content slides
        pts_back = []
        pts_front = []
        for x in range(0, w + 16, 16):
            t = x / w
            y1 = int(h * 0.68 + math.sin(t * 2.3 * math.pi + 0.7) * (h * 0.18))
            y2 = int(h * 0.50 + math.sin(t * 2.0 * math.pi + 2.1) * (h * 0.16))
            pts_back.append((x, y1))
            pts_front.append((x, y2))
        d.polygon([(0, 0), (w, 0)] + list(reversed(pts_back)), fill=(*c_mid, 195))
        d.polygon([(0, 0), (w, 0)] + list(reversed(pts_front)), fill=(*c_main, 245))

    buf = io.BytesIO()
    im.save(buf, format="PNG")
    return buf.getvalue()


@lru_cache(maxsize=48)
def _make_canva_arch_bg_png(
    secondary: tuple[int, int, int],
    accent: tuple[int, int, int],
    w: int = 580,
    h: int = 860,
) -> bytes:
    """Render soft Canva 2026 editorial open-arch frame + lower pedestal with zero seam behind cover mascot."""
    im = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    # Soft outer architectural rim + crisp cream outline arch (transparent center so mascot blends seamlessly)
    d.arc((18, 45, w - 12, h - 100), start=180, end=360, fill=(*secondary, 185), width=24)
    d.line([(30, (45 + h - 100) // 2), (30, h - 180)], fill=(*secondary, 185), width=24)
    d.line([(w - 24, (45 + h - 100) // 2), (w - 24, h - 180)], fill=(*secondary, 185), width=24)
    d.arc((48, 72, w - 42, h - 130), start=180, end=360, fill=(255, 248, 240, 185), width=4)
    # Warm lower editorial plinth safely below the mascot slot
    d.rectangle((24, int(h * 0.72), w - 16, h), fill=(*secondary, 210))
    d.rectangle((24, int(h * 0.72), w - 16, int(h * 0.74)), fill=(*accent, 235))
    buf = io.BytesIO()
    im.save(buf, format="PNG")
    return buf.getvalue()


@lru_cache(maxsize=48)
def _make_bauhaus_shapes_png(
    primary: tuple[int, int, int],
    secondary: tuple[int, int, int],
    accent: tuple[int, int, int],
    w: int = 520,
    h: int = 860,
) -> bytes:
    """Render bold Bauhaus quarter-circle + geometric block poster artwork."""
    im = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    d.pieslice((60, 40, w + 160, 480), start=90, end=270, fill=(*secondary, 225))
    d.rectangle((240, 420, 460, 680), fill=(*accent, 230))
    d.ellipse((90, 540, 290, 740), fill=(255, 255, 255, 55), outline=(255, 255, 255, 210), width=5)
    buf = io.BytesIO()
    im.save(buf, format="PNG")
    return buf.getvalue()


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
        elif theme.chrome_style == "editorial_band":
            top_band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.32), Inches(0), Inches(13.013), Inches(0.22))
            top_band.fill.solid()
            top_band.fill.fore_color.rgb = RGBColor(*theme.accent)
            top_band.line.fill.background()
            side_col = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(10.65), Inches(0.22), Inches(2.683), Inches(7.28))
            side_col.fill.solid()
            side_col.fill.fore_color.rgb = RGBColor(*theme.secondary)
            side_col.line.fill.background()
            _set_shape_alpha(side_col, 24000)
            rule = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(10.55), Inches(0.95), Inches(0.05), Inches(5.6))
            rule.fill.solid()
            rule.fill.fore_color.rgb = RGBColor(*theme.accent)
            rule.line.fill.background()
        elif theme.chrome_style == "split_ribbon":
            diag = slide.shapes.add_shape(MSO_SHAPE.RIGHT_TRIANGLE, Inches(8.6), Inches(0), Inches(4.733), Inches(7.5))
            diag.fill.solid()
            diag.fill.fore_color.rgb = RGBColor(*theme.secondary)
            diag.line.fill.background()
            _set_shape_alpha(diag, 30000)
            bot_rib = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.32), Inches(7.26), Inches(13.013), Inches(0.24))
            bot_rib.fill.solid()
            bot_rib.fill.fore_color.rgb = RGBColor(*theme.accent)
            bot_rib.line.fill.background()
        elif theme.chrome_style == "glass_dark":
            glow1 = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(8.8), Inches(-1.4), Inches(6.0), Inches(6.0))
            glow1.fill.solid()
            glow1.fill.fore_color.rgb = RGBColor(*theme.primary)
            glow1.line.fill.background()
            _set_shape_alpha(glow1, 16000)
            glow2 = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(9.9), Inches(3.8), Inches(4.6), Inches(4.6))
            glow2.fill.solid()
            glow2.fill.fore_color.rgb = RGBColor(*theme.secondary)
            glow2.line.fill.background()
            _set_shape_alpha(glow2, 20000)
            top_glow = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.32), Inches(0), Inches(13.013), Inches(0.10))
            top_glow.fill.solid()
            top_glow.fill.fore_color.rgb = RGBColor(*theme.primary)
            top_glow.line.fill.background()
        elif theme.chrome_style == "minimal_frame":
            frame_top = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.65), Inches(0.45), Inches(12.033), Inches(0.035))
            frame_top.fill.solid()
            frame_top.fill.fore_color.rgb = RGBColor(*theme.secondary)
            frame_top.line.fill.background()
            frame_bot = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.65), Inches(7.02), Inches(12.033), Inches(0.035))
            frame_bot.fill.solid()
            frame_bot.fill.fore_color.rgb = RGBColor(*theme.secondary)
            frame_bot.line.fill.background()
            accent_sq = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(10.8), Inches(1.1), Inches(1.8), Inches(5.3))
            accent_sq.fill.solid()
            accent_sq.fill.fore_color.rgb = RGBColor(*theme.accent)
            accent_sq.line.fill.background()
            _set_shape_alpha(accent_sq, 22000)
        elif theme.chrome_style == "corner_accent":
            tl = slide.shapes.add_shape(MSO_SHAPE.RIGHT_TRIANGLE, Inches(0), Inches(0), Inches(3.2), Inches(2.2))
            tl.fill.solid()
            tl.fill.fore_color.rgb = RGBColor(*theme.accent)
            tl.line.fill.background()
            _set_shape_alpha(tl, 24000)
            bar_b = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(7.1), Inches(11.733), Inches(0.14))
            bar_b.fill.solid()
            bar_b.fill.fore_color.rgb = RGBColor(*theme.primary)
            bar_b.line.fill.background()
        elif theme.chrome_style == "ribbon_footer":
            rib = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(6.55), Inches(13.333), Inches(0.95))
            rib.fill.solid()
            rib.fill.fore_color.rgb = RGBColor(*theme.primary)
            rib.line.fill.background()
            accent_line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(6.48), Inches(13.333), Inches(0.07))
            accent_line.fill.solid()
            accent_line.fill.fore_color.rgb = RGBColor(*theme.accent)
            accent_line.line.fill.background()
        elif theme.chrome_style == "dual_bar":
            top_b = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.22))
            top_b.fill.solid()
            top_b.fill.fore_color.rgb = RGBColor(*theme.primary)
            top_b.line.fill.background()
            sec_b = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0.22), Inches(6.0), Inches(0.09))
            sec_b.fill.solid()
            sec_b.fill.fore_color.rgb = RGBColor(*theme.accent)
            sec_b.line.fill.background()
        elif theme.chrome_style == "slidesgo_wave":
            wave_png = _make_slidesgo_wave_png(theme.primary, theme.secondary, theme.bg, mode="bottom_cover")
            slide.shapes.add_picture(io.BytesIO(wave_png), Inches(0), Inches(5.35), width=Inches(13.333), height=Inches(2.15))
        elif theme.chrome_style == "canva_arch":
            arch_png = _make_canva_arch_bg_png(theme.secondary, theme.accent)
            slide.shapes.add_picture(io.BytesIO(arch_png), Inches(8.85), Inches(0.65), width=Inches(4.15), height=Inches(6.85))
            pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.85), Inches(6.52), Inches(2.8), Inches(0.10))
            pill.fill.solid()
            pill.fill.fore_color.rgb = RGBColor(*theme.accent)
            pill.line.fill.background()
        elif theme.chrome_style == "slideshare_geo":
            poly1 = slide.shapes.add_shape(MSO_SHAPE.RIGHT_TRIANGLE, Inches(8.25), Inches(0), Inches(5.083), Inches(7.5))
            poly1.fill.solid()
            poly1.fill.fore_color.rgb = RGBColor(*theme.secondary)
            poly1.line.fill.background()
            _set_shape_alpha(poly1, 86000)
            poly2 = slide.shapes.add_shape(MSO_SHAPE.RIGHT_TRIANGLE, Inches(9.75), Inches(1.8), Inches(3.583), Inches(5.7))
            poly2.fill.solid()
            poly2.fill.fore_color.rgb = RGBColor(*theme.accent)
            poly2.line.fill.background()
            _set_shape_alpha(poly2, 55000)
        elif theme.chrome_style == "bento_modern":
            for bx, by, bw, bh, bcol, al in (
                (9.25, 0.75, 3.45, 2.70, theme.secondary, 28000),
                (9.25, 3.70, 1.62, 2.95, theme.accent, 34000),
                (11.08, 3.70, 1.62, 2.95, theme.secondary, 22000),
            ):
                tile = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(bx), Inches(by), Inches(bw), Inches(bh))
                tile.fill.solid()
                tile.fill.fore_color.rgb = RGBColor(*bcol)
                tile.line.color.rgb = RGBColor(255, 255, 255)
                tile.line.width = Pt(1.0)
                _set_shape_alpha(tile, al)
        elif theme.chrome_style == "chalkboard_edu":
            board = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.58), Inches(0.42), Inches(12.20), Inches(6.66))
            board.fill.background()
            board.line.color.rgb = RGBColor(*theme.secondary)
            board.line.width = Pt(3.0)
            tab = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(10.45), Inches(0.30), Inches(1.85), Inches(0.45))
            tab.fill.solid()
            tab.fill.fore_color.rgb = RGBColor(*theme.accent)
            tab.line.fill.background()
        elif theme.chrome_style == "bauhaus_bold":
            bh_png = _make_bauhaus_shapes_png(theme.primary, theme.secondary, theme.accent)
            slide.shapes.add_picture(io.BytesIO(bh_png), Inches(9.20), Inches(0.35), width=Inches(3.85), height=Inches(6.75))
        elif theme.chrome_style == "clean_card_frame":
            frame = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.45), Inches(0.42), Inches(12.433), Inches(6.66))
            frame.fill.solid()
            frame.fill.fore_color.rgb = RGBColor(*theme.surface)
            frame.line.color.rgb = RGBColor(*theme.border)
            frame.line.width = Pt(1.2)
            _set_shape_alpha(frame, 88000)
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
    elif theme.chrome_style == "editorial_band":
        # Modern Executive Top Architectural Band + Crisp Accent Line + Clean Footer
        top_band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.14))
        top_band.fill.solid()
        top_band.fill.fore_color.rgb = RGBColor(*theme.primary)
        top_band.line.fill.background()

        left_rail = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0.14), Inches(0.14), Inches(7.36))
        left_rail.fill.solid()
        left_rail.fill.fore_color.rgb = RGBColor(*theme.secondary)
        left_rail.line.fill.background()

        prog_w = max(0.5, 13.193 * (slide_number / max(total_slides, 1)))
        prog = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.14), Inches(0.14), Inches(prog_w), Inches(0.04))
        prog.fill.solid()
        prog.fill.fore_color.rgb = RGBColor(*theme.accent)
        prog.line.fill.background()

        footer_line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.55), Inches(6.98), Inches(12.233), Inches(0.018))
        footer_line.fill.solid()
        footer_line.fill.fore_color.rgb = RGBColor(*theme.border)
        footer_line.line.fill.background()

        ft_box = slide.shapes.add_textbox(Inches(0.55), Inches(7.04), Inches(9.8), Inches(0.34))
        set_pptx_text(ft_box.text_frame, presentation_title[:95], is_heading=False, size_pt=10.0, color_rgb=theme.text_muted, line_spacing=1.1)

        num_pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(11.78), Inches(7.05), Inches(1.00), Inches(0.32))
        num_pill.fill.solid()
        num_pill.fill.fore_color.rgb = RGBColor(*theme.secondary)
        num_pill.line.fill.background()
        num_pill.text_frame.vertical_anchor = 3
        set_pptx_text(num_pill.text_frame, f"{slide_number} / {total_slides}", is_heading=False, size_pt=10.0, bold=True, color_rgb=(255, 255, 255), alignment=PP_ALIGN.CENTER, line_spacing=1.0)
    elif theme.chrome_style == "minimal_frame":
        # Ultra-Clean 2026 Contemporary Gallery Frame
        top_rule = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.55), Inches(0.10), Inches(12.233), Inches(0.035))
        top_rule.fill.solid()
        top_rule.fill.fore_color.rgb = RGBColor(*theme.primary)
        top_rule.line.fill.background()

        top_dot = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.55), Inches(0.10), Inches(max(0.6, 12.233 * (slide_number / max(total_slides, 1)))), Inches(0.055))
        top_dot.fill.solid()
        top_dot.fill.fore_color.rgb = RGBColor(*theme.secondary)
        top_dot.line.fill.background()

        footer_line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.55), Inches(7.00), Inches(12.233), Inches(0.015))
        footer_line.fill.solid()
        footer_line.fill.fore_color.rgb = RGBColor(*theme.border)
        footer_line.line.fill.background()

        ft_box = slide.shapes.add_textbox(Inches(0.55), Inches(7.04), Inches(9.8), Inches(0.34))
        set_pptx_text(ft_box.text_frame, presentation_title[:95], is_heading=False, size_pt=10.0, color_rgb=theme.text_muted, line_spacing=1.1)

        num_box = slide.shapes.add_textbox(Inches(11.68), Inches(7.04), Inches(1.10), Inches(0.34))
        set_pptx_text(num_box.text_frame, f"{slide_number} / {total_slides}", is_heading=False, size_pt=10.5, bold=True, color_rgb=theme.primary, alignment=PP_ALIGN.RIGHT, line_spacing=1.0)
    elif theme.chrome_style == "slidesgo_wave":
        top_wave = _make_slidesgo_wave_png(theme.primary, theme.secondary, theme.bg, mode="top_content", w=1600, h=140)
        slide.shapes.add_picture(io.BytesIO(top_wave), Inches(0), Inches(0), width=Inches(13.333), height=Inches(0.42))
        bot_wave = _make_slidesgo_wave_png(theme.secondary, theme.accent, theme.bg, mode="bottom_cover", w=1600, h=140)
        slide.shapes.add_picture(io.BytesIO(bot_wave), Inches(0), Inches(7.16), width=Inches(13.333), height=Inches(0.34))
    elif theme.chrome_style == "canva_arch":
        arch_top = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0), Inches(0), Inches(4.2), Inches(0.11))
        arch_top.fill.solid()
        arch_top.fill.fore_color.rgb = RGBColor(*theme.primary)
        arch_top.line.fill.background()
        arch_dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(12.25), Inches(-0.45), Inches(1.55), Inches(1.55))
        arch_dot.fill.solid()
        arch_dot.fill.fore_color.rgb = RGBColor(*theme.secondary)
        arch_dot.line.fill.background()
        _set_shape_alpha(arch_dot, 22000)
    elif theme.chrome_style == "slideshare_geo":
        g1 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.10))
        g1.fill.solid()
        g1.fill.fore_color.rgb = RGBColor(*theme.primary)
        g1.line.fill.background()
        g_tri = slide.shapes.add_shape(MSO_SHAPE.RIGHT_TRIANGLE, Inches(11.65), Inches(0), Inches(1.683), Inches(0.85))
        g_tri.fill.solid()
        g_tri.fill.fore_color.rgb = RGBColor(*theme.secondary)
        g_tri.line.fill.background()
        _set_shape_alpha(g_tri, 30000)
    elif theme.chrome_style == "bento_modern":
        outer = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.30), Inches(0.18), Inches(12.733), Inches(6.74))
        outer.fill.solid()
        outer.fill.fore_color.rgb = RGBColor(*theme.surface)
        outer.line.color.rgb = RGBColor(*theme.border)
        outer.line.width = Pt(1.25)
        _set_shape_alpha(outer, 94000)
        b_tag = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.48), Inches(0.08), Inches(2.2), Inches(0.16))
        b_tag.fill.solid()
        b_tag.fill.fore_color.rgb = RGBColor(*theme.primary)
        b_tag.line.fill.background()
    elif theme.chrome_style == "chalkboard_edu":
        board_in = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.28), Inches(0.18), Inches(12.773), Inches(6.74))
        board_in.fill.background()
        board_in.line.color.rgb = RGBColor(*theme.primary)
        board_in.line.width = Pt(2.0)
        mark = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(0.22), Inches(7.5))
        mark.fill.solid()
        mark.fill.fore_color.rgb = RGBColor(*theme.secondary)
        mark.line.fill.background()
    elif theme.chrome_style == "bauhaus_bold":
        b1 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(4.4), Inches(0.12))
        b1.fill.solid()
        b1.fill.fore_color.rgb = RGBColor(*theme.primary)
        b1.line.fill.background()
        b2 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(4.4), Inches(0), Inches(2.4), Inches(0.12))
        b2.fill.solid()
        b2.fill.fore_color.rgb = RGBColor(*theme.secondary)
        b2.line.fill.background()
        b3 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6.8), Inches(0), Inches(1.4), Inches(0.12))
        b3.fill.solid()
        b3.fill.fore_color.rgb = RGBColor(*theme.accent)
        b3.line.fill.background()
    elif theme.chrome_style == "corner_accent":
        c_top = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(3.8), Inches(0.11))
        c_top.fill.solid()
        c_top.fill.fore_color.rgb = RGBColor(*theme.primary)
        c_top.line.fill.background()
        c_acc = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(3.8), Inches(0), Inches(1.4), Inches(0.11))
        c_acc.fill.solid()
        c_acc.fill.fore_color.rgb = RGBColor(*theme.accent)
        c_acc.line.fill.background()
    elif theme.chrome_style == "ribbon_footer":
        r_top = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.08))
        r_top.fill.solid()
        r_top.fill.fore_color.rgb = RGBColor(*theme.primary)
        r_top.line.fill.background()
        r_bot = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(7.42), Inches(13.333), Inches(0.08))
        r_bot.fill.solid()
        r_bot.fill.fore_color.rgb = RGBColor(*theme.accent)
        r_bot.line.fill.background()
    elif theme.chrome_style == "dual_bar":
        d1 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.10))
        d1.fill.solid()
        d1.fill.fore_color.rgb = RGBColor(*theme.primary)
        d1.line.fill.background()
        d2 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0.10), Inches(4.5), Inches(0.05))
        d2.fill.solid()
        d2.fill.fore_color.rgb = RGBColor(*theme.accent)
        d2.line.fill.background()
    elif theme.chrome_style == "clean_card_frame":
        cframe = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.32), Inches(0.24), Inches(12.693), Inches(6.65))
        cframe.fill.solid()
        cframe.fill.fore_color.rgb = RGBColor(*theme.surface)
        cframe.line.color.rgb = RGBColor(*theme.border)
        cframe.line.width = Pt(1.0)
        _set_shape_alpha(cframe, 92000)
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

    if theme.chrome_style not in ("audit_slant", "editorial_band", "minimal_frame"):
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
