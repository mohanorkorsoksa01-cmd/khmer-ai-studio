"""
Executive Editorial Vector Visuals & Khmer Ornamental Motifs Engine (v12.8 PRO MAX)
===================================================================================
100% Executive, Adult, University & Corporate Editorial Vector Scenes (1,323 unique scenes!)
Zero emojis, zero smileys, zero childish cartoons. Dynamic theme-color recoloring,
crisp 1200px HD transparent PNG rendering via PyMuPDF, editable Vector SVG export,
subtle Keynote Motion GIF for PowerPoint slides, and 1-Click .ZIP pack builder.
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
from typing import Optional, Union

import fitz  # PyMuPDF
import httpx
from PIL import Image, ImageDraw

from ..config import BASE_DIR, OUTPUTS_DIR

DATA_DIR = Path(__file__).resolve().parent.parent / "data"
CATALOG_JSON_PATH = DATA_DIR / "pro_scenes_catalog.json"
BUNDLED_SCENES_DIR = DATA_DIR / "pro_scenes_bundled"

ASSETS_CACHE_DIR = BASE_DIR / "generated_assets"
SRC_SVG_CACHE_DIR = ASSETS_CACHE_DIR / "pro_scenes_svg"
ASSETS_CACHE_DIR.mkdir(parents=True, exist_ok=True)
SRC_SVG_CACHE_DIR.mkdir(parents=True, exist_ok=True)

CATEGORY_LABELS_KM: dict[str, str] = {
    "all": "ទាំងអស់ (1,323 ម៉ូតវិជ្ជាជីវៈ)",
    "business_exec": "ធុរកិច្ច គ្រប់គ្រង & ថ្នាក់ដឹកនាំ",
    "finance_audit": "ហិរញ្ញវត្ថុ គណនេយ្យ & សវនកម្ម",
    "data_analytics": "វិភាគទិន្នន័យ ក្រាហ្វិក & KPI",
    "law_policy": "ច្បាប់ កិច្ចសន្យា & អភិបាលកិច្ច",
    "education_uni": "សាកលវិទ្យាល័យ បង្រៀន & ស្រាវជ្រាវ",
    "marketing_growth": "ទីផ្សារ យុទ្ធសាស្ត្រ & កំណើន",
    "team_workplace": "ការិយាល័យ & ក្រុមការងារ",
    "tech_digital": "បច្ចេកវិទ្យា AI & ឌីជីថល",
    "medical_public": "សុខាភិបាល វិទ្យាសាស្ត្រ & សង្គម",
    "planning_goals": "ផែនការ ដំណើរការ & សមិទ្ធផល",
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


def _rgb_to_hex(rgb: tuple[int, int, int]) -> str:
    return f"#{max(0, min(255, rgb[0])):02x}{max(0, min(255, rgb[1])):02x}{max(0, min(255, rgb[2])):02x}"


def _normalize_hex_color(color: Optional[str], default: str = "#0d7a86") -> str:
    c = (color or "").strip()
    if re.fullmatch(r"#?[0-9a-fA-F]{6}", c):
        return c if c.startswith("#") else f"#{c}"
    return default


def _cache_key(prefix: str, *parts) -> Path:
    raw = "|".join(str(p) for p in parts)
    digest = hashlib.md5(raw.encode("utf-8")).hexdigest()[:14]
    ext = "gif" if "gif" in prefix else ("svg" if "svg" in prefix else "png")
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
# 2. 1,323 EXECUTIVE EDITORIAL VECTOR SCENES CATALOG & VECTOR/PNG/GIF ENGINE
# =============================================================================
def _load_pro_scenes_catalog() -> dict[str, dict]:
    if not CATALOG_JSON_PATH.exists():
        return {}
    raw = json.loads(CATALOG_JSON_PATH.read_text(encoding="utf-8"))
    items = raw if isinstance(raw, list) else list(raw.values()) if isinstance(raw, dict) else []
    catalog: dict[str, dict] = {}
    for item in items:
        if not isinstance(item, dict) or not item.get("id"):
            continue
        aid = item["id"]
        entry = dict(item)
        entry.setdefault("label_km", entry.get("title_km", aid))
        entry.setdefault("label_en", entry.get("title_en", aid))
        entry.setdefault("title_km", entry["label_km"])
        entry.setdefault("title_en", entry["label_en"])
        entry.setdefault("domains", ["general"])
        entry.setdefault("tags", [])
        catalog[aid] = entry
    return catalog


VISUAL_ASSET_CATALOG: dict[str, dict] = _load_pro_scenes_catalog()
CATALOG = VISUAL_ASSET_CATALOG

_CATEGORY_FALLBACK_IDS: dict[str, str] = {
    "business_exec": "business_deal",
    "finance_audit": "financial_data",
    "data_analytics": "data_report",
    "law_policy": "agreement",
    "education_uni": "educator",
    "marketing_growth": "marketing",
    "team_workplace": "team_work",
    "tech_digital": "analytics",
    "medical_public": "medical_research",
    "planning_goals": "organizing_projects",
}

_DOMAIN_MASCOT_MAP: dict[str, str] = {
    "law": "agreement",
    "audit_eval": "data_report",
    "economics": "growth_analytics",
    "accounting": "financial_data",
    "finance": "investing",
    "management": "business_deal",
    "marketing": "marketing",
    "data_analysis": "analytics",
    "data_evaluation": "metrics",
    "education": "educator",
    "tech": "dashboard",
    "medical": "medical_research",
    "general": "presentation",
}

_DOMAIN_TOPIC_POOL: dict[str, tuple[str, ...]] = {
    "law": ("agreement", "contract", "accept_terms", "signing", "certificate"),
    "audit_eval": ("data_report", "analytics", "audit", "metrics", "data_trends"),
    "economics": ("growth_analytics", "investing", "financial_data", "bar_chart", "revenue"),
    "accounting": ("financial_data", "pie_graph", "bar_chart", "dashboard", "revenue"),
    "finance": ("investing", "financial_data", "revenue", "growth_analytics", "business_deal"),
    "management": ("business_deal", "leadership", "management", "team_work", "roadmap"),
    "marketing": ("marketing", "growth_analytics", "presentation", "keynote", "target"),
    "data_analysis": ("analytics", "data_report", "dashboard", "data_trends", "pie_graph"),
    "data_evaluation": ("metrics", "data_report", "segmentation", "decision", "goals"),
    "education": ("educator", "professor", "certificate", "knowledge", "researching"),
    "tech": ("dashboard", "analytics", "security", "collaboration", "organizing_projects"),
    "medical": ("medical_research", "doctors", "researching", "data_report", "certificate"),
    "general": ("presentation", "keynote", "business_deal", "team_work", "goals"),
}


def get_visual_catalog_count() -> int:
    return len(VISUAL_ASSET_CATALOG)


def list_visual_assets(category: Optional[str] = None, query: str = "", limit: int = 0) -> list[dict]:
    items = list(VISUAL_ASSET_CATALOG.values())
    cat = (category or "").strip().lower()
    if cat and cat != "all":
        items = [it for it in items if it.get("category") == cat]
    q = (query or "").strip().lower()
    if q:
        items = [
            it
            for it in items
            if q in it["id"].lower()
            or q in it.get("label_km", "").lower()
            or q in it.get("label_en", "").lower()
            or q in it.get("category", "").lower()
            or q in " ".join(str(t) for t in it.get("tags", [])).lower()
            or q in " ".join(str(d) for d in it.get("domains", [])).lower()
        ]
    if limit and limit > 0:
        items = items[:limit]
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


def _bundled_fallback_svg(category: str) -> bytes:
    cand_id = _CATEGORY_FALLBACK_IDS.get(category, "business_deal")
    for aid in (cand_id, "business_deal", "data_report", "agreement", "educator", "financial_data"):
        fp = BUNDLED_SCENES_DIR / f"{aid}.svg"
        if fp.exists() and fp.stat().st_size > 100:
            return fp.read_bytes()
    for fp in sorted(BUNDLED_SCENES_DIR.glob("*.svg")):
        return fp.read_bytes()
    return b'<svg xmlns="http://www.w3.org/2000/svg" width="400" height="300" viewBox="0 0 400 300"><rect width="400" height="300" rx="16" fill="#f8fafc"/><circle cx="200" cy="150" r="72" fill="#0d7a86"/></svg>'


_CDN_OFFLINE_UNTIL: float = 0.0


def _fetch_pro_scene_svg_source(asset_id: str) -> bytes:
    """Load real editorial SVG from local cache -> bundled pack -> jsDelivr/GitHub CDN."""
    global _CDN_OFFLINE_UNTIL
    aid = _resolve_existing_asset_id(asset_id)
    meta = VISUAL_ASSET_CATALOG.get(aid)
    if not meta:
        return _bundled_fallback_svg("business_exec")

    cache_file = SRC_SVG_CACHE_DIR / f"{aid}.svg"
    if cache_file.exists() and cache_file.stat().st_size > 120:
        return cache_file.read_bytes()

    bundled_file = BUNDLED_SCENES_DIR / f"{aid}.svg"
    if bundled_file.exists() and bundled_file.stat().st_size > 120:
        return bundled_file.read_bytes()

    if time.monotonic() >= _CDN_OFFLINE_UNTIL:
        urls = [meta["cdn_url"]]
        if meta.get("svg_path"):
            urls.append(
                f"https://raw.githubusercontent.com/balazser/undraw-svg-collection/main/{meta['svg_path']}"
            )
        for u in urls:
            try:
                with httpx.Client(timeout=4.5, follow_redirects=True) as client:
                    r = client.get(u)
                    if r.status_code == 200 and "<svg" in r.text[:500]:
                        cache_file.write_bytes(r.content)
                        return r.content
            except Exception:
                _CDN_OFFLINE_UNTIL = time.monotonic() + 45.0
                break

    return _bundled_fallback_svg(meta.get("category", "business_exec"))


def _recolor_svg(svg_text: str, accent_hex: str = "#0d7a86") -> bytes:
    """Resolve CSS var(--primary-svg-color) & legacy unDraw purple to the active brand hex."""
    hex_col = _normalize_hex_color(accent_hex, "#0d7a86")
    s = re.sub(r"var\(\s*--primary-svg-color[^)]*\)", hex_col, svg_text, flags=re.IGNORECASE)
    s = re.sub(r"#6c63ff\b", hex_col, s, flags=re.IGNORECASE)

    # Ensure explicit width/height attributes from viewBox when omitted so PyMuPDF renders reliably
    m_svg = re.search(r"<svg\b([^>]*)>", s, flags=re.IGNORECASE)
    if m_svg:
        attrs = m_svg.group(1)
        if not re.search(r"\bwidth\s*=", attrs, flags=re.IGNORECASE) or not re.search(r"\bheight\s*=", attrs, flags=re.IGNORECASE):
            m_vb = re.search(r'viewBox\s*=\s*["\']\s*([\d.\-]+)\s+([\d.\-]+)\s+([\d.]+)\s+([\d.]+)\s*["\']', attrs, flags=re.IGNORECASE)
            if m_vb:
                vw, vh = m_vb.group(3), m_vb.group(4)
                extra = ""
                if not re.search(r"\bwidth\s*=", attrs, flags=re.IGNORECASE):
                    extra += f' width="{vw}"'
                if not re.search(r"\bheight\s*=", attrs, flags=re.IGNORECASE):
                    extra += f' height="{vh}"'
                if extra:
                    s = s[: m_svg.start(1)] + attrs + extra + s[m_svg.end(1) :]
    return s.encode("utf-8")


def _render_svg_to_png(svg_bytes: bytes, width_px: int = 960) -> bytes:
    """Rasterize any recolored vector SVG to crisp transparent RGBA PNG using PyMuPDF."""
    doc = fitz.open(stream=svg_bytes, filetype="svg")
    try:
        page = doc[0]
        pw = max(float(page.rect.width), 1.0)
        scale = max(0.5, float(width_px) / pw)
        pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=True)
        return pix.tobytes("png")
    finally:
        doc.close()


def _png_to_executive_motion_gif(
    png_bytes: bytes,
    out_path: Path,
    bg_rgb: tuple[int, int, int],
    size: Union[int, tuple[int, int]] = (420, 320),
    target_frames: int = 16,
    halo_rgb: tuple[int, int, int] = (234, 179, 8),
) -> bytes:
    """
    Create a subtle, calm executive Keynote-grade Motion GIF from a transparent vector PNG.
    Zero childish bounce/spinning — gentle vertical float + subtle corner indicator pulse.
    """
    if isinstance(size, int):
        W, H = size, max(120, int(round(size * 0.76)))
    else:
        W, H = int(size[0]), int(size[1])

    im = Image.open(io.BytesIO(png_bytes)).convert("RGBA")
    is_dark = (bg_rgb[0] + bg_rgb[1] + bg_rgb[2]) < 340

    bg_plate = Image.new("RGBA", (W, H), (*bg_rgb, 255))
    if is_dark:
        # Crisp luminous executive frosted card on dark slide covers so charcoal vector suits stand out!
        dr = ImageDraw.Draw(bg_plate)
        card_pad = max(8, int(min(W, H) * 0.04))
        ring_col = _blend(bg_rgb, halo_rgb, 0.78)
        dr.rounded_rectangle(
            (card_pad, card_pad, W - card_pad, H - card_pad),
            radius=max(12, int(min(W, H) * 0.08)),
            fill=(248, 250, 252, 248),
            outline=(*ring_col, 255),
            width=max(2, min(W, H) // 90),
        )

    pad_x = max(16, int(W * 0.08))
    pad_y = max(14, int(H * 0.08))
    avail_w = max(40, W - pad_x * 2)
    avail_h = max(40, H - pad_y * 2)

    scale = min(avail_w / max(im.width, 1), avail_h / max(im.height, 1))
    sw = max(20, int(round(im.width * scale)))
    sh = max(20, int(round(im.height * scale)))
    fg_rgba = im.resize((sw, sh), Image.Resampling.LANCZOS)

    base_x = (W - sw) // 2
    base_y = (H - sh) // 2

    pal_frames: list[Image.Image] = []
    amp = max(2.0, min(5.0, H * 0.014))
    for fi in range(target_frames):
        phase = (fi / max(target_frames, 1)) * 2.0 * math.pi
        dy = int(round(math.sin(phase) * amp))
        canvas = bg_plate.copy()
        y_pos = max(4, min(H - sh - 4, base_y + dy))
        canvas.alpha_composite(fg_rgba, dest=(base_x, y_pos))

        # Subtle glowing status node pulse in top-right card margin
        pulse = 0.5 + 0.5 * math.sin(phase)
        dr_f = ImageDraw.Draw(canvas)
        dot_r = max(3, min(W, H) // 75)
        dot_cx = W - max(18, int(W * 0.075))
        dot_cy = max(16, int(H * 0.085))
        dot_col = _blend(halo_rgb, (255, 255, 255), 0.35 * pulse)
        dr_f.ellipse(
            (dot_cx - dot_r, dot_cy - dot_r, dot_cx + dot_r, dot_cy + dot_r),
            fill=(*dot_col, int(185 + 65 * pulse)),
        )
        pal_frames.append(canvas.convert("RGB").quantize(colors=248, method=Image.Quantize.MEDIANCUT))

    pal_frames[0].save(
        str(out_path),
        save_all=True,
        append_images=pal_frames[1:],
        optimize=False,
        duration=75,
        loop=0,
    )
    return out_path.read_bytes()


def get_visual_asset_svg(asset_id: str, color: str = "#0d7a86") -> bytes:
    """Return clean theme-recolored Vector SVG bytes for any of the 1,323 scenes."""
    aid = _resolve_existing_asset_id(asset_id)
    hex_col = _normalize_hex_color(color, "#0d7a86")
    raw_svg = _fetch_pro_scene_svg_source(aid).decode("utf-8", errors="ignore")
    return _recolor_svg(raw_svg, accent_hex=hex_col)


def get_visual_asset_hd_png(asset_id: str, color: str = "#0d7a86", width_px: int = 1200) -> bytes:
    """Render & cache crisp 1200px transparent HD PNG of any scene in the chosen brand color."""
    aid = _resolve_existing_asset_id(asset_id)
    hex_col = _normalize_hex_color(color, "#0d7a86")
    cache_p = _cache_key("proscene_hd_png_v1", aid, hex_col, width_px)
    if cache_p.exists() and cache_p.stat().st_size > 512:
        return cache_p.read_bytes()
    svg_bytes = get_visual_asset_svg(aid, color=hex_col)
    png_bytes = _render_svg_to_png(svg_bytes, width_px=width_px)
    cache_p.write_bytes(png_bytes)
    return png_bytes


# Backward-compatible alias
get_visual_asset_hd_apng = get_visual_asset_hd_png


def get_visual_asset_gif(
    asset_id: str,
    primary_rgb: tuple[int, int, int] = (15, 35, 66),
    secondary_rgb: tuple[int, int, int] = (13, 122, 134),
    accent_rgb: tuple[int, int, int] = (217, 119, 6),
    bg_rgb: tuple[int, int, int] = (248, 250, 252),
    size: Union[int, tuple[int, int]] = (420, 320),
    target_frames: int = 16,
    color: Optional[str] = None,
) -> bytes:
    """Render & cache a calm executive Motion GIF for PowerPoint slides & gallery preview."""
    aid = _resolve_existing_asset_id(asset_id)
    hex_col = _normalize_hex_color(color, _rgb_to_hex(secondary_rgb))
    path = _cache_key("proscene_gif_v1", aid, hex_col, bg_rgb, size, target_frames)
    if path.exists() and path.stat().st_size > 512:
        return path.read_bytes()

    svg_bytes = get_visual_asset_svg(aid, color=hex_col)
    w_px = 680 if (isinstance(size, int) or size[0] <= 460) else 960
    png_bytes = _render_svg_to_png(svg_bytes, width_px=w_px)
    return _png_to_executive_motion_gif(
        png_bytes,
        path,
        bg_rgb=bg_rgb,
        size=size,
        target_frames=target_frames,
        halo_rgb=accent_rgb,
    )


def get_domain_mascot_gif(
    domain: str,
    primary_rgb: tuple[int, int, int],
    secondary_rgb: tuple[int, int, int],
    accent_rgb: tuple[int, int, int],
    bg_rgb: tuple[int, int, int] = (248, 250, 252),
) -> bytes:
    """Return flagship Executive Editorial Vector Motion GIF matching the presentation domain."""
    dom = (domain or "general").strip().lower()
    preferred = _DOMAIN_MASCOT_MAP.get(dom, "presentation")
    return get_visual_asset_gif(preferred, primary_rgb, secondary_rgb, accent_rgb, bg_rgb=bg_rgb, target_frames=16)


def get_domain_topic_visual_gif(
    domain: str,
    primary_rgb: tuple[int, int, int],
    secondary_rgb: tuple[int, int, int],
    accent_rgb: tuple[int, int, int],
    surface_rgb: tuple[int, int, int] = (255, 255, 255),
    variant: int = 0,
) -> bytes:
    """Return varied domain-matched Editorial Vector Motion GIF (`variant` 0..4)."""
    dom = (domain or "general").strip().lower()
    pool = _DOMAIN_TOPIC_POOL.get(dom, _DOMAIN_TOPIC_POOL["general"])
    chosen = pool[variant % len(pool)]
    return get_visual_asset_gif(chosen, primary_rgb, secondary_rgb, accent_rgb, bg_rgb=surface_rgb, size=(480, 360), target_frames=20)


def pick_auto_visuals_for_deck(domain: str, mode: str, deck_len: int, seed_text: str = "") -> list[str]:
    """
    Pick a diverse, non-repeating sequence of Executive Editorial Vector Scenes
    tailored to the presentation's domain, teaching/exec mode, and exact topic.
    """
    if not VISUAL_ASSET_CATALOG:
        return []

    dom = (domain or "general").strip().lower()
    if dom == "auto":
        dom = "general"

    by_cat: dict[str, list[str]] = {}
    bundled_first: dict[str, list[str]] = {}
    for aid, meta in VISUAL_ASSET_CATALOG.items():
        by_cat.setdefault(meta["category"], []).append(aid)
        if meta.get("bundled"):
            bundled_first.setdefault(meta["category"], []).append(aid)

    if dom == "law":
        order = ["law_policy", "business_exec", "data_analytics", "team_workplace", "planning_goals", "finance_audit"]
    elif dom in ("audit_eval", "accounting", "finance", "economics"):
        order = ["finance_audit", "data_analytics", "law_policy", "business_exec", "team_workplace", "planning_goals"]
    elif dom in ("data_analysis", "data_evaluation"):
        order = ["data_analytics", "tech_digital", "business_exec", "finance_audit", "planning_goals", "team_workplace"]
    elif dom == "marketing":
        order = ["marketing_growth", "business_exec", "data_analytics", "team_workplace", "planning_goals", "tech_digital"]
    elif dom == "tech":
        order = ["tech_digital", "data_analytics", "team_workplace", "business_exec", "planning_goals", "law_policy"]
    elif dom == "medical":
        order = ["medical_public", "data_analytics", "education_uni", "team_workplace", "law_policy", "planning_goals"]
    elif mode == "teaching" or dom == "education":
        order = ["education_uni", "team_workplace", "data_analytics", "planning_goals", "business_exec", "law_policy"]
    else:
        order = ["business_exec", "data_analytics", "team_workplace", "planning_goals", "finance_audit", "education_uni"]

    seed_offset = int(hashlib.md5(f"{dom}|{mode}|{seed_text}".encode("utf-8")).hexdigest()[:8], 16)
    picks: list[str] = []
    need = max(16, deck_len + 6)

    for step in range(need * 3):
        if len(picks) >= need:
            break
        cat = order[(step + seed_offset) % len(order)]
        pool = (
            bundled_first.get(cat)
            if step < 10 and bundled_first.get(cat)
            else (by_cat.get(cat) or list(VISUAL_ASSET_CATALOG.keys()))
        )
        if pool:
            idx = (seed_offset + step * 7 + len(picks) * 5) % len(pool)
            cand = pool[idx]
            if cand not in picks:
                picks.append(cand)
    return picks


def build_visual_assets_zip(
    category: str = "all",
    asset_ids: Optional[list[str]] = None,
    fmt: str = "png",
    color: str = "#0d7a86",
    max_items: int = 60,
) -> Path:
    """
    Build (or return cached) 1-Click downloadable ZIP archive of Executive Editorial Vector Scenes.
    Supports fmt='png' (HD transparent PNG), fmt='svg' (editable Vector SVG), or fmt='gif' (Motion GIF).
    """
    cat = (category or "all").strip().lower()
    if cat != "all" and not any(v["category"] == cat for v in VISUAL_ASSET_CATALOG.values()):
        cat = "all"
    use_fmt = fmt.strip().lower() if fmt and fmt.strip().lower() in ("png", "svg", "gif") else "png"
    hex_col = _normalize_hex_color(color, "#0d7a86")
    col_tag = hex_col.lstrip("#").lower()

    if asset_ids:
        items = [VISUAL_ASSET_CATALOG[aid] for aid in asset_ids if aid in VISUAL_ASSET_CATALOG]
    else:
        items = list_visual_assets(None if cat == "all" else cat)

    # Prioritize pre-bundled crisp items + evenly sample up to `max_items` so ZIP returns reliably fast!
    bundled_items = [it for it in items if it.get("bundled")]
    other_items = [it for it in items if not it.get("bundled")]
    selected = (bundled_items + other_items)[: max(1, min(max_items, len(items)))]

    OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)
    zip_path = OUTPUTS_DIR / f"Khmer_AI_Editorial_{cat}_{use_fmt}_{col_tag}_v12_8.zip"
    if zip_path.exists() and zip_path.stat().st_size > 1024 and not asset_ids:
        return zip_path

    def _render_item(meta: dict) -> tuple[str, bytes]:
        aid = meta["id"]
        c_name = meta["category"]
        safe_en = re.sub(r"[^A-Za-z0-9_-]+", "_", meta.get("label_en", aid)).strip("_") or aid
        if use_fmt == "svg":
            data = get_visual_asset_svg(aid, color=hex_col)
        elif use_fmt == "gif":
            data = get_visual_asset_gif(aid, color=hex_col, size=(380, 288), target_frames=12)
        else:
            data = get_visual_asset_hd_png(aid, color=hex_col, width_px=960)
        arc_path = f"{c_name}/{safe_en}.{use_fmt}" if cat == "all" else f"{safe_en}.{use_fmt}"
        return arc_path, data

    tmp_zip = OUTPUTS_DIR / f".tmp_{zip_path.name}"
    with zipfile.ZipFile(tmp_zip, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        manifest_lines = [
            f"Khmer AI Studio v12.8 PRO MAX - Executive Editorial Vector Scenes ({cat}: {len(selected)} {use_fmt.upper()} files, Brand Color {hex_col})",
            "Compatible with MS PowerPoint, Google Slides, Canva, Figma & Illustrator",
            "",
        ]
        with ThreadPoolExecutor(max_workers=8) as pool:
            for arc_path, raw_data in pool.map(_render_item, selected):
                zf.writestr(arc_path, raw_data)
                manifest_lines.append(arc_path)
        zf.writestr("README_EDITORIAL_SCENES.txt", "\n".join(manifest_lines).encode("utf-8"))

    tmp_zip.replace(zip_path)
    return zip_path
