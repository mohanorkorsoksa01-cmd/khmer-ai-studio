"""
Studio 3D Animated Visuals & Modernized Khmer Ornamental Motifs Engine (v12.7 PRO MAX)
======================================================================================
100% Real Studio 3D Microsoft Fluent Animated Assets (1,673 globally unique subjects!)
Zero primitive 2D/MS-Paint cartoon drawings. Compatible natively with PowerPoint (.pptx),
Canva, and instant browser 1-Click GIF / HD 3D APNG / ZIP downloads!

Includes:
  1. 1,673 globally unique Studio 3D subjects across 10 clean categories:
     professions, kids_people, people_actions, animals, legal_biz_objects,
     places_travel, gestures, activities_awards, symbols_icons, expressions_food.
  2. Pre-bundled flagship 3D APNGs (`backend/app/data/fluent_3d_bundled/`) for instant
     0ms offline slide rendering + on-demand jsDelivr/GitHub CDN cache for all 1,673 assets.
  3. Clean APNG -> Looping PowerPoint GIF converter (supports both animated APNGs and
     kinetic 3D levitation for single-frame 3D assets, with crisp dark-bg halo contrast).
  4. Fast 1-Click ZIP archive builder per category or full Studio 3D collection.
  5. Modernized Cambodian Khmer ornamental corners, dividers, and Angkor cover skyline.
"""

from __future__ import annotations

import hashlib
import io
import json
import math
import re
import time
import zipfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from typing import Optional

import httpx
from PIL import Image, ImageDraw

from ..config import BASE_DIR, OUTPUTS_DIR

DATA_DIR = Path(__file__).resolve().parent.parent / "data"
CATALOG_JSON_PATH = DATA_DIR / "fluent_3d_catalog.json"
BUNDLED_3D_DIR = DATA_DIR / "fluent_3d_bundled"

ASSETS_CACHE_DIR = BASE_DIR / "generated_assets"
SRC_3D_CACHE_DIR = ASSETS_CACHE_DIR / "fluent3d_src"
ASSETS_CACHE_DIR.mkdir(parents=True, exist_ok=True)
SRC_3D_CACHE_DIR.mkdir(parents=True, exist_ok=True)

CATEGORY_LABELS_KM: dict[str, str] = {
    "all": "ទាំងអស់ (1,673 ប្រភេទ)",
    "professions": "មុខរបរ & វិជ្ជាជីវៈ 3D",
    "kids_people": "កុមារ សិស្ស & មនុស្ស 3D",
    "people_actions": "សកម្មភាពមនុស្ស 3D",
    "animals": "សត្វគ្រប់ប្រភេទ 3D",
    "legal_biz_objects": "វត្ថុច្បាប់ អាជីវកម្ម & ការងារ 3D",
    "places_travel": "អគារ ទីកន្លែង & ដំណើរ 3D",
    "gestures": "កាយវិការដៃ 3D",
    "activities_awards": "កីឡា សិល្បៈ & ពានរង្វាន់ 3D",
    "symbols_icons": "និមិត្តសញ្ញា & គំនូសតាង 3D",
    "expressions_food": "អារម្មណ៍ & វត្ថុទូទៅ 3D",
}


def _rgba(rgb: tuple[int, int, int], alpha: int = 255) -> tuple[int, int, int, int]:
    return (rgb[0], rgb[1], rgb[2], alpha)


def _blend(c1: tuple[int, int, int], c2: tuple[int, int, int], t: float) -> tuple[int, int, int]:
    t = max(0.0, min(1.0, t))
    return (
        int(c1[0] + (c2[0] - c1[0]) * t),
        int(c1[1] + (c2[1] - c1[1]) * t),
        int(c1[2] + (c2[2] - c1[2]) * t),
    )


def _cache_key(prefix: str, *parts) -> Path:
    raw = "|".join(str(p) for p in parts)
    digest = hashlib.md5(raw.encode("utf-8")).hexdigest()[:14]
    ext = "gif" if "gif" in prefix else "png"
    return ASSETS_CACHE_DIR / f"{prefix}_{digest}.{ext}"


def _draw_star(
    draw: ImageDraw.ImageDraw,
    cx: float,
    cy: float,
    r_outer: float,
    r_inner: float,
    points: int,
    angle_deg: float,
    fill_rgba: tuple[int, int, int, int],
) -> None:
    pts: list[tuple[float, float]] = []
    for i in range(points * 2):
        r = r_outer if i % 2 == 0 else r_inner
        rad = math.radians(angle_deg + i * (180.0 / points) - 90.0)
        pts.append((cx + math.cos(rad) * r, cy + math.sin(rad) * r))
    draw.polygon(pts, fill=fill_rgba)


def _draw_khmer_lotus_petal(
    draw: ImageDraw.ImageDraw,
    cx: float,
    cy: float,
    length: float,
    width: float,
    angle_deg: float,
    fill_rgba: tuple[int, int, int, int],
    outline_rgba: tuple[int, int, int, int] | None = None,
) -> None:
    """Draw a sleek modernized Cambodian lotus/romduol pointed petal."""
    rad = math.radians(angle_deg)
    cos_a, sin_a = math.cos(rad), math.sin(rad)

    def _rot(x: float, y: float) -> tuple[float, float]:
        return (cx + x * cos_a - y * sin_a, cy + x * sin_a + y * cos_a)

    local_pts = [
        (0.0, 0.0),
        (length * 0.30, -width * 0.52),
        (length * 0.72, -width * 0.36),
        (length, 0.0),
        (length * 0.72, width * 0.36),
        (length * 0.30, width * 0.52),
    ]
    pts = [_rot(x, y) for x, y in local_pts]
    draw.polygon(pts, fill=fill_rgba, outline=outline_rgba)


# =============================================================================
# 1. MODERNIZED KHMER ORNAMENTAL MOTIFS (`ក្បាច់ម៉ូតបែបខ្មែរកែច្នៃទំនើបកម្ម`)
# =============================================================================
def get_khmer_corner_motif_png(
    primary_rgb: tuple[int, int, int],
    gold_rgb: tuple[int, int, int] = (202, 138, 4),
    corner: str = "bottom_right",
) -> bytes:
    """Generate a sleek geometric Khmer Romduol / Lotus corner ornament (transparent PNG)."""
    path = _cache_key("khmer_corner_png_v1", primary_rgb, gold_rgb, corner)
    if path.exists():
        return path.read_bytes()

    size = 240
    S = size * 2
    im = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    ax, ay = S - 28, S - 28

    for r, col, w in (
        (330, _rgba(gold_rgb, 70), 4),
        (275, _rgba(primary_rgb, 55), 5),
        (210, _rgba(gold_rgb, 110), 4),
    ):
        d.arc((ax - r, ay - r, ax + r, ay + r), start=180, end=270, fill=col, width=w)

    for ang_deg, length, width, col in (
        (225, 225, 58, _rgba(gold_rgb, 155)),
        (205, 195, 44, _rgba(primary_rgb, 125)),
        (245, 195, 44, _rgba(primary_rgb, 125)),
        (190, 150, 32, _rgba(gold_rgb, 130)),
        (260, 150, 32, _rgba(gold_rgb, 130)),
        (225, 140, 34, _rgba(primary_rgb, 165)),
    ):
        _draw_khmer_lotus_petal(d, ax, ay, length, width, ang_deg, col, outline_rgba=_rgba(gold_rgb, 190))

    for ang_deg in (195, 210, 225, 240, 255):
        rad = math.radians(ang_deg)
        jx = ax + math.cos(rad) * 275
        jy = ay + math.sin(rad) * 275
        _draw_star(d, jx, jy, 15, 7, 4, ang_deg, _rgba(gold_rgb, 195))

    d.ellipse((ax - 34, ay - 34, ax + 34, ay + 34), fill=_rgba(gold_rgb, 210))
    d.ellipse((ax - 18, ay - 18, ax + 18, ay + 18), fill=_rgba(primary_rgb, 220))

    if corner == "top_right":
        im = im.transpose(Image.Transpose.FLIP_TOP_BOTTOM)
    elif corner == "bottom_left":
        im = im.transpose(Image.Transpose.FLIP_LEFT_RIGHT)
    elif corner == "top_left":
        im = im.transpose(Image.Transpose.FLIP_LEFT_RIGHT).transpose(Image.Transpose.FLIP_TOP_BOTTOM)

    out = im.resize((size, size), Image.Resampling.LANCZOS)
    out.save(str(path), format="PNG")
    return path.read_bytes()


def get_khmer_divider_png(
    primary_rgb: tuple[int, int, int],
    gold_rgb: tuple[int, int, int] = (202, 138, 4),
) -> bytes:
    """Generate a crisp modernized Cambodian diamond-lotus horizontal ornament bar (transparent PNG)."""
    path = _cache_key("khmer_divider_png_v1", primary_rgb, gold_rgb)
    if path.exists():
        return path.read_bytes()

    w, h = 640, 44
    W, H = w * 2, h * 2
    im = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    cy, cx = H // 2, W // 2
    d.line([(40, cy), (cx - 110, cy)], fill=_rgba(gold_rgb, 210), width=5)
    d.line([(cx + 110, cy), (W - 40, cy)], fill=_rgba(gold_rgb, 210), width=5)
    d.line([(120, cy - 8), (cx - 135, cy - 8)], fill=_rgba(primary_rgb, 110), width=2)
    d.line([(cx + 135, cy - 8), (W - 120, cy - 8)], fill=_rgba(primary_rgb, 110), width=2)
    _draw_khmer_lotus_petal(d, cx, cy, 92, 34, 0, _rgba(gold_rgb, 230))
    _draw_khmer_lotus_petal(d, cx, cy, 92, 34, 180, _rgba(gold_rgb, 230))
    _draw_khmer_lotus_petal(d, cx, cy, 36, 26, -90, _rgba(primary_rgb, 210))
    _draw_khmer_lotus_petal(d, cx, cy, 36, 26, 90, _rgba(primary_rgb, 210))
    _draw_star(d, cx, cy, 24, 11, 4, 0, _rgba(gold_rgb, 255))
    d.ellipse((cx - 8, cy - 8, cx + 8, cy + 8), fill=_rgba(primary_rgb, 255))

    out = im.resize((w, h), Image.Resampling.LANCZOS)
    out.save(str(path), format="PNG")
    return path.read_bytes()


def get_angkor_modern_skyline_png(
    primary_rgb: tuple[int, int, int],
    accent_rgb: tuple[int, int, int],
) -> bytes:
    """Generate modernized Cambodian skyline + stylized Angkor lotus spire silhouette for covers."""
    path = _cache_key("angkor_skyline_png_v1", primary_rgb, accent_rgb)
    if path.exists():
        return path.read_bytes()

    w, h = 1280, 220
    im = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    sil_col = _rgba(_blend(primary_rgb, (0, 0, 0), 0.25), 78)
    spire_col = _rgba(accent_rgb, 62)

    buildings = [
        (20, 125, 78), (88, 92, 134), (142, 130, 198), (208, 72, 264),
        (274, 112, 338), (348, 86, 405), (860, 95, 922), (932, 64, 988),
        (998, 108, 1060), (1070, 82, 1125), (1135, 122, 1196), (1205, 98, 1265),
    ]
    for x0, top_y, x1 in buildings:
        d.rectangle((x0, top_y, x1, h), fill=sil_col)
        mx = (x0 + x1) // 2
        if top_y < 100:
            d.rectangle((mx - 2, top_y - 26, mx + 2, top_y), fill=sil_col)

    def _draw_prang(cx: int, base_w: int, peak_y: int, col):
        pts = [
            (cx - base_w, h),
            (cx - int(base_w * 0.72), peak_y + int((h - peak_y) * 0.58)),
            (cx - int(base_w * 0.45), peak_y + int((h - peak_y) * 0.30)),
            (cx, peak_y),
            (cx + int(base_w * 0.45), peak_y + int((h - peak_y) * 0.30)),
            (cx + int(base_w * 0.72), peak_y + int((h - peak_y) * 0.58)),
            (cx + base_w, h),
        ]
        d.polygon(pts, fill=col)

    _draw_prang(510, 74, 90, spire_col)
    _draw_prang(640, 96, 36, spire_col)
    _draw_prang(770, 74, 90, spire_col)
    d.rectangle((420, h - 42, 860, h), fill=sil_col)

    im.save(str(path), format="PNG")
    return path.read_bytes()


# =============================================================================
# 2. 1,673 STUDIO 3D ANIMATED FLUENT CATALOG & GIF / HD APNG RENDERER
# =============================================================================
def _load_studio_3d_catalog() -> dict[str, dict]:
    if CATALOG_JSON_PATH.exists():
        data = json.loads(CATALOG_JSON_PATH.read_text(encoding="utf-8"))
        if isinstance(data, dict):
            return data
    return {}


VISUAL_ASSET_CATALOG: dict[str, dict] = _load_studio_3d_catalog()

_CATEGORY_FALLBACK_IDS: dict[str, str] = {
    "professions": "professions_woman_judge",
    "kids_people": "professions_boy",
    "people_actions": "professions_woman_teacher",
    "animals": "animals_lion",
    "legal_biz_objects": "legal_biz_objects_balance_scale",
    "places_travel": "places_travel_classical_building",
    "gestures": "activities_awards_trophy",
    "activities_awards": "activities_awards_trophy",
    "symbols_icons": "activities_awards_sparkles",
    "expressions_food": "professions_girl",
}

_DOMAIN_MASCOT_MAP: dict[str, str] = {
    "law": "professions_woman_judge",
    "audit_eval": "professions_detective",
    "economics": "professions_woman_office_worker",
    "accounting": "professions_woman_office_worker",
    "finance": "professions_man_judge",
    "management": "professions_woman_teacher",
    "marketing": "places_travel_rocket",
    "data_analysis": "legal_biz_objects_bar_chart",
    "data_evaluation": "legal_biz_objects_microscope",
    "education": "professions_man_teacher",
    "tech": "places_travel_rocket",
    "medical": "legal_biz_objects_microscope",
    "general": "professions_boy",
}

_DOMAIN_TOPIC_POOL: dict[str, tuple[str, ...]] = {
    "law": ("legal_biz_objects_balance_scale", "places_travel_classical_building", "professions_woman_judge", "professions_detective"),
    "audit_eval": ("legal_biz_objects_microscope", "legal_biz_objects_bar_chart", "professions_detective", "activities_awards_trophy"),
    "economics": ("legal_biz_objects_bar_chart", "places_travel_rocket", "activities_awards_trophy", "professions_woman_office_worker"),
    "accounting": ("legal_biz_objects_bar_chart", "legal_biz_objects_balance_scale", "professions_woman_office_worker", "activities_awards_sparkles"),
    "finance": ("legal_biz_objects_bar_chart", "activities_awards_trophy", "places_travel_rocket", "professions_man_judge"),
    "management": ("activities_awards_trophy", "places_travel_rocket", "professions_woman_teacher", "legal_biz_objects_bar_chart"),
    "marketing": ("places_travel_rocket", "activities_awards_trophy", "animals_butterfly", "activities_awards_sparkles"),
    "data_analysis": ("legal_biz_objects_bar_chart", "legal_biz_objects_microscope", "places_travel_rocket", "professions_detective"),
    "data_evaluation": ("legal_biz_objects_microscope", "activities_awards_trophy", "legal_biz_objects_balance_scale", "animals_owl"),
    "education": ("professions_man_teacher", "professions_woman_teacher", "professions_boy", "animals_owl"),
    "tech": ("places_travel_rocket", "legal_biz_objects_microscope", "legal_biz_objects_bar_chart", "activities_awards_sparkles"),
    "medical": ("legal_biz_objects_microscope", "animals_dolphin", "professions_woman_office_worker", "activities_awards_sparkles"),
    "general": ("places_travel_rocket", "activities_awards_trophy", "animals_lion", "legal_biz_objects_bar_chart"),
}


def get_visual_catalog_count() -> int:
    return len(VISUAL_ASSET_CATALOG)


def list_visual_assets(category: str | None = None) -> list[dict]:
    items = list(VISUAL_ASSET_CATALOG.values())
    if category and category != "all":
        items = [it for it in items if it["category"] == category]
    return items


def _resolve_existing_asset_id(preferred_id: str, category_hint: str = "") -> str:
    if preferred_id in VISUAL_ASSET_CATALOG:
        return preferred_id
    if category_hint and _CATEGORY_FALLBACK_IDS.get(category_hint) in VISUAL_ASSET_CATALOG:
        return _CATEGORY_FALLBACK_IDS[category_hint]
    for fid in _CATEGORY_FALLBACK_IDS.values():
        if fid in VISUAL_ASSET_CATALOG:
            return fid
    return next(iter(VISUAL_ASSET_CATALOG), "")


def _bundled_fallback_bytes(category: str) -> bytes:
    cand_id = _CATEGORY_FALLBACK_IDS.get(category, "professions_woman_judge")
    for aid in (cand_id, "professions_woman_judge", "animals_lion", "legal_biz_objects_balance_scale"):
        fp = BUNDLED_3D_DIR / f"{aid}.png"
        if fp.exists():
            return fp.read_bytes()
    for fp in sorted(BUNDLED_3D_DIR.glob("*.png")):
        return fp.read_bytes()
    return b""


_CDN_OFFLINE_UNTIL: float = 0.0


def _fetch_studio_3d_source(asset_id: str) -> bytes:
    """Load real Studio 3D APNG from local cache -> bundled pack -> jsDelivr/GitHub CDN."""
    global _CDN_OFFLINE_UNTIL
    meta = VISUAL_ASSET_CATALOG.get(asset_id)
    if not meta:
        return _bundled_fallback_bytes("professions")

    cache_file = SRC_3D_CACHE_DIR / f"{asset_id}.png"
    if cache_file.exists() and cache_file.stat().st_size > 512:
        return cache_file.read_bytes()

    bundled_file = BUNDLED_3D_DIR / f"{asset_id}.png"
    if bundled_file.exists() and bundled_file.stat().st_size > 512:
        return bundled_file.read_bytes()

    if time.monotonic() >= _CDN_OFFLINE_UNTIL:
        urls = [meta["cdn_url"]]
        if meta.get("repo_path"):
            from urllib.parse import quote
            qpath = "/".join(quote(seg) for seg in meta["repo_path"].split("/"))
            urls.append(f"https://raw.githubusercontent.com/Tarikul-Islam-Anik/Animated-Fluent-Emojis/master/{qpath}")

        for u in urls:
            try:
                with httpx.Client(timeout=4.0, follow_redirects=True) as client:
                    r = client.get(u)
                    if r.status_code == 200 and len(r.content) > 512:
                        cache_file.write_bytes(r.content)
                        return r.content
            except Exception:
                _CDN_OFFLINE_UNTIL = time.monotonic() + 45.0
                break

    return _bundled_fallback_bytes(meta.get("category", "professions"))


def _apng_to_looping_gif(
    raw_png_bytes: bytes,
    out_path: Path,
    bg_rgb: tuple[int, int, int],
    size: int = 200,
    target_frames: int = 20,
    halo_rgb: tuple[int, int, int] = (234, 179, 8),
) -> bytes:
    """Convert a Studio 3D APNG (or static 3D PNG) into a crisp looping PowerPoint GIF."""
    im = Image.open(io.BytesIO(raw_png_bytes))
    is_dark = (bg_rgb[0] + bg_rgb[1] + bg_rgb[2]) < 340
    bg_plate = Image.new("RGBA", (size, size), (*bg_rgb, 255))
    if is_dark:
        # Soft luminous studio backdrop disk on dark slide covers so silhouettes stand out sharply!
        dr = ImageDraw.Draw(bg_plate)
        glow_col = _blend(bg_rgb, (255, 255, 255), 0.14)
        ring_col = _blend(bg_rgb, halo_rgb, 0.72)
        pad = max(6, int(size * 0.04))
        dr.ellipse((pad, pad, size - pad, size - pad), fill=(*glow_col, 255), outline=(*ring_col, 255), width=max(2, size // 55))

    n_fr = getattr(im, "n_frames", 1) if getattr(im, "is_animated", False) else 1
    pal_frames: list[Image.Image] = []
    pad_inner = max(8, int(size * 0.08))
    sprite_box = size - pad_inner * 2

    if n_fr >= 2:
        # Smooth frame interpolation across `target_frames` so even 10-frame bundled APNGs produce >=20 crisp frames!
        src_rgbas: list[Image.Image] = []
        for idx in range(n_fr):
            im.seek(idx)
            src_rgbas.append(im.convert("RGBA").resize((sprite_box, sprite_box), Image.Resampling.LANCZOS))
        for i in range(target_frames):
            pos = (i / max(target_frames - 1, 1)) * (n_fr - 1)
            lo = int(math.floor(pos))
            hi = min(n_fr - 1, lo + 1)
            frac = pos - lo
            rgba = src_rgbas[lo] if lo == hi else Image.blend(src_rgbas[lo], src_rgbas[hi], frac)
            canvas = bg_plate.copy()
            canvas.alpha_composite(rgba, dest=(pad_inner, pad_inner))
            pal_frames.append(canvas.convert("RGB").quantize(colors=248, method=Image.Quantize.MEDIANCUT))
    else:
        # Static 3D asset (e.g. Balance Scale): add ultra-smooth 3D levitation + gentle tilt!
        base_rgba = im.convert("RGBA").resize((int(sprite_box * 0.92), int(sprite_box * 0.92)), Image.Resampling.LANCZOS)
        for fi in range(target_frames):
            phase = (fi / target_frames) * 2.0 * math.pi
            dy = int(round(math.sin(phase) * (size * 0.032)))
            angle = math.sin(phase) * 3.5
            tilted = base_rgba.rotate(angle, resample=Image.Resampling.BICUBIC, expand=False)
            canvas = bg_plate.copy()
            dx = (size - tilted.width) // 2
            y_pos = max(2, min(size - tilted.height - 2, (size - tilted.height) // 2 + dy))
            canvas.alpha_composite(tilted, dest=(dx, y_pos))
            pal_frames.append(canvas.convert("RGB").quantize(colors=248, method=Image.Quantize.MEDIANCUT))

    pal_frames[0].save(
        str(out_path),
        save_all=True,
        append_images=pal_frames[1:],
        optimize=False,
        duration=65,
        loop=0,
    )
    return out_path.read_bytes()


def get_visual_asset_gif(
    asset_id: str,
    primary_rgb: tuple[int, int, int],
    secondary_rgb: tuple[int, int, int],
    accent_rgb: tuple[int, int, int],
    bg_rgb: tuple[int, int, int] = (248, 250, 252),
    size: int = 200,
    target_frames: int = 20,
) -> bytes:
    """Render & cache a looping Studio 3D GIF for PowerPoint slides & gallery fallback."""
    aid = _resolve_existing_asset_id(asset_id)
    path = _cache_key("fluent3d_gif_v2", aid, bg_rgb, size, target_frames)
    if path.exists():
        return path.read_bytes()

    raw_bytes = _fetch_studio_3d_source(aid)
    return _apng_to_looping_gif(
        raw_bytes,
        path,
        bg_rgb=bg_rgb,
        size=size,
        target_frames=target_frames,
        halo_rgb=accent_rgb,
    )


def get_visual_asset_hd_apng(asset_id: str) -> bytes:
    """Return full-resolution transparent Studio 3D APNG for Canva/PowerPoint/Video 1-Click HD download."""
    aid = _resolve_existing_asset_id(asset_id)
    return _fetch_studio_3d_source(aid)


def get_domain_mascot_gif(
    domain: str,
    primary_rgb: tuple[int, int, int],
    secondary_rgb: tuple[int, int, int],
    accent_rgb: tuple[int, int, int],
    bg_rgb: tuple[int, int, int] = (248, 250, 252),
) -> bytes:
    """Return flagship Studio 3D animated character/subject GIF matching the presentation domain."""
    dom = (domain or "general").strip().lower()
    preferred = _DOMAIN_MASCOT_MAP.get(dom, "professions_boy")
    return get_visual_asset_gif(preferred, primary_rgb, secondary_rgb, accent_rgb, bg_rgb=bg_rgb, target_frames=20)


def get_domain_topic_visual_gif(
    domain: str,
    primary_rgb: tuple[int, int, int],
    secondary_rgb: tuple[int, int, int],
    accent_rgb: tuple[int, int, int],
    surface_rgb: tuple[int, int, int] = (255, 255, 255),
    variant: int = 0,
) -> bytes:
    """Return varied Studio 3D animated topic infographic GIF (`variant` 0..3) per domain."""
    dom = (domain or "general").strip().lower()
    pool = _DOMAIN_TOPIC_POOL.get(dom, _DOMAIN_TOPIC_POOL["general"])
    chosen = pool[variant % len(pool)]
    return get_visual_asset_gif(chosen, primary_rgb, secondary_rgb, accent_rgb, bg_rgb=surface_rgb, size=240, target_frames=20)


def pick_auto_visuals_for_deck(domain: str, mode: str, deck_len: int, seed_text: str = "") -> list[str]:
    """
    Intelligently pick a diverse, non-repeating sequence of Studio 3D animated subjects
    tailored to the presentation's domain, teaching/exec mode, and exact topic (`seed_text`).
    """
    if not VISUAL_ASSET_CATALOG:
        return []

    dom = (domain or "general").strip().lower()
    if dom == "auto":
        dom = "general"

    by_cat: dict[str, list[str]] = {}
    bundled_first: dict[str, list[str]] = {}
    for aid, meta in VISUAL_ASSET_CATALOG.items():
        score = 2 if dom in meta.get("domains", []) else 0
        if mode == "teaching" and meta["category"] in ("kids_people", "animals", "activities_awards"):
            score += 2
        if dom == "law" and meta["category"] in ("professions", "legal_biz_objects", "places_travel"):
            score += 3
        if score > 0 or meta["category"] in ("professions", "legal_biz_objects", "animals", "activities_awards", "places_travel", "kids_people"):
            by_cat.setdefault(meta["category"], []).append(aid)
            if meta.get("bundled"):
                bundled_first.setdefault(meta["category"], []).append(aid)

    if dom == "law":
        order = ["professions", "legal_biz_objects", "places_travel", "animals", "activities_awards", "kids_people"]
    elif dom in ("audit_eval", "accounting", "finance", "economics", "marketing", "data_analysis", "data_evaluation"):
        order = ["legal_biz_objects", "professions", "activities_awards", "places_travel", "animals", "symbols_icons"]
    elif mode == "teaching" or dom == "education":
        order = ["professions", "kids_people", "animals", "legal_biz_objects", "activities_awards", "places_travel"]
    else:
        order = ["professions", "animals", "legal_biz_objects", "activities_awards", "places_travel", "kids_people"]

    seed_offset = int(hashlib.md5(f"{dom}|{mode}|{seed_text}".encode("utf-8")).hexdigest()[:8], 16)
    picks: list[str] = []
    need = max(16, deck_len + 6)

    # Start with bundled flagship 3D assets aligned with seed_offset (guarantees 0ms fast crisp covers!)
    for step in range(need * 3):
        if len(picks) >= need:
            break
        cat = order[(step + seed_offset) % len(order)]
        pool = (
            bundled_first.get(cat)
            if step < 8 and bundled_first.get(cat)
            else (by_cat.get(cat) or [k for k, v in VISUAL_ASSET_CATALOG.items() if v["category"] == cat])
        )
        if pool:
            idx = (seed_offset + step * 7 + len(picks) * 5) % len(pool)
            cand = pool[idx]
            if cand not in picks:
                picks.append(cand)
    return picks


def build_visual_assets_zip(category: str = "all") -> Path:
    """
    Build (or return cached) 1-Click downloadable ZIP archive of Studio 3D animated GIFs.
    Supports category='all' (all 1,673 assets in 10 folders) or any single category.
    """
    cat = (category or "all").strip().lower()
    if cat != "all" and not any(v["category"] == cat for v in VISUAL_ASSET_CATALOG.values()):
        cat = "all"

    OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)
    zip_path = OUTPUTS_DIR / f"Khmer_AI_Studio_3D_{cat}_v12_7.zip"
    if zip_path.exists() and zip_path.stat().st_size > 2048:
        return zip_path

    items = list_visual_assets(None if cat == "all" else cat)

    def _render_item(meta: dict) -> tuple[str, bytes]:
        aid = meta["id"]
        c_name = meta["category"]
        gif_data = get_visual_asset_gif(
            aid,
            (15, 35, 66),
            (13, 148, 136),
            (217, 119, 6),
            bg_rgb=(248, 250, 252),
            size=160,
            target_frames=10,
        )
        safe_en = re.sub(r"[^A-Za-z0-9_-]+", "_", meta["label_en"]).strip("_")
        arc_path = f"{c_name}/{safe_en or aid}.gif" if cat == "all" else f"{safe_en or aid}.gif"
        return arc_path, gif_data

    tmp_zip = OUTPUTS_DIR / f".tmp_{zip_path.name}"
    with zipfile.ZipFile(tmp_zip, "w", compression=zipfile.ZIP_STORED) as zf:
        manifest_lines = [
            f"Khmer AI Studio v12.7 PRO MAX - Studio 3D Animations Pack ({cat}: {len(items)} GIFs)",
            "100% Real Microsoft Fluent 3D Animated Art • Compatible with MS PowerPoint, Canva & Video Editors",
            "",
        ]
        # Process in bounded chunks of 80 so memory stays flat even for all 1,673 items!
        for start in range(0, len(items), 80):
            batch = items[start : start + 80]
            with ThreadPoolExecutor(max_workers=10) as pool:
                for arc_path, gif_data in pool.map(_render_item, batch):
                    zf.writestr(arc_path, gif_data)
                    manifest_lines.append(arc_path)
        zf.writestr("README_STUDIO_3D.txt", "\n".join(manifest_lines).encode("utf-8"))

    tmp_zip.replace(zip_path)
    return zip_path
