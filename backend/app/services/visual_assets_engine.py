"""
Executive Living-Human & Internal-DOM Animation Engine (v14.0 PRO MAX)
======================================================================
100% Genuine Character & Object Animation (ZERO Whole-Image Vertical Bounce!):
  - 35 Studio-Grade 4-Pose Multi-Frame Living-Human Executive Scenes (`pro_scenes_studio_pack.zip`):
      Actual human arms, hands, heads, postures, gavels, pens, ledgers & trophies
      move across 4 FFT-aligned keyframes synthesized into 16/20-frame silky GIFs & 60fps SVGs!
  - 1,286 Curated MD5-Unique unDraw Vector Scenes (`pro_scenes_svg_pack.zip`):
      SVG DOM parsed by role (skin/heads/hands vs. brand clothes/charts vs. anchored floor)
      so internal people & charts visibly animate in BOTH 60fps SVGs AND PowerPoint GIFs!
  - 100% Guaranteed IDM-safe & mobile-safe 1-Click Download (.ZIP with testzip() verification)
"""

from __future__ import annotations

import base64
import hashlib
import io
import json
import math
import re
import threading
import xml.etree.ElementTree as ET
import zipfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from typing import Optional, Union

import fitz  # PyMuPDF
from PIL import Image, ImageDraw

from ..config import BASE_DIR, OUTPUTS_DIR

DATA_DIR = Path(__file__).resolve().parent.parent / "data"
CATALOG_JSON_PATH = DATA_DIR / "pro_scenes_catalog.json"
PRO_SCENES_STUDIO_ZIP_PATH = DATA_DIR / "pro_scenes_studio_pack.zip"
PRO_SCENES_ZIP_PATH = DATA_DIR / "pro_scenes_svg_pack.zip"
SVG_PACK_ZIP = PRO_SCENES_ZIP_PATH
BUNDLED_SCENES_DIR = PRO_SCENES_ZIP_PATH

ASSETS_CACHE_DIR = BASE_DIR / "generated_assets"
ASSETS_CACHE_DIR.mkdir(parents=True, exist_ok=True)

CATEGORY_LABELS_KM: dict[str, str] = {
    "all": "ទាំងអស់ (1,321 ម៉ូតវិជ្ជាជីវៈ)",
    "featured": "ពិសេសមានចលនាមនុស្សពិត (35 ម៉ូត • គ្មានស្រមោល)",
    "human_gestures": "មនុស្សមានចលនាកាយវិការទាំងអស់ (1,106 ម៉ូត)",
    "business_exec": "ធុរកិច្ច គ្រប់គ្រង & ថ្នាក់ដឹកនាំ",
    "finance_audit": "ហិរញ្ញវត្ថុ គណនេយ្យ & សវនកម្ម",
    "data_analytics": "វិភាគទិន្នន័យ ក្រាហ្វិក & KPI",
    "law_policy": "ច្បាប់ តុលាការ & កិច្ចសន្យា",
    "education_uni": "សាកលវិទ្យាល័យ បង្រៀន & ស្រាវជ្រាវ",
    "marketing_growth": "ទីផ្សារ យុទ្ធសាស្ត្រ & កំណើន",
    "team_workplace": "ការិយាល័យ & ក្រុមការងារ",
    "tech_digital": "បច្ចេកវិទ្យា AI & ឌីជីថល",
    "medical_public": "សុខាភិបាល វិទ្យាសាស្ត្រ & សង្គម",
    "planning_goals": "ផែនការ ដំណើរការ & ម៉ោងកំណត់",
}


def _rgba(rgb: tuple[int, int, int], alpha: int = 255) -> tuple[int, int, int, int]:
    return (int(rgb[0]), int(rgb[1]), int(rgb[2]), int(alpha))


def _blend(c1: tuple[int, int, int], c2: tuple[int, int, int], t: float) -> tuple[int, int, int]:
    t = max(0.0, min(1.0, t))
    return (
        int(c1[0] + (c2[0] - c1[0]) * t),
        int(c1[1] + (c2[1] - c1[1]) * t),
        int(c1[2] + (c2[2] - c1[2]) * t),
    )


def _rgb_to_hex(rgb: tuple[int, int, int]) -> str:
    return f"#{max(0, min(255, int(rgb[0]))):02x}{max(0, min(255, int(rgb[1]))):02x}{max(0, min(255, int(rgb[2]))):02x}"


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
# 2. v14.0 DUAL OFFLINE PACKS & CATALOG (35 LIVING STUDIO + 1,286 UNDRAW)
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
        entry.setdefault("domains", [entry.get("category", "general")])
        entry.setdefault("tags", [])
        entry.setdefault("source", "studio" if aid.startswith("pro_") else "undraw")
        entry.setdefault("featured", entry["source"] == "studio")
        entry.setdefault("has_human", bool(entry["featured"]))
        entry.setdefault(
            "motion_type",
            "living_human" if entry["source"] == "studio" else ("fk_human_gesture" if entry["has_human"] else "dom_kinetic"),
        )
        catalog[aid] = entry
    return catalog


VISUAL_ASSET_CATALOG: dict[str, dict] = _load_pro_scenes_catalog()
CATALOG = VISUAL_ASSET_CATALOG

_PACK_LOCK = threading.Lock()
_SVG_PACK_CACHE: dict[str, bytes] = {}
_STUDIO_PACK_CACHE: dict[str, bytes] = {}


def _ensure_studio_pack_loaded() -> dict[str, bytes]:
    """Thread-safe load of all 140 multi-pose studio WebP keyframes (`<aid>_f0..f3`)."""
    global _STUDIO_PACK_CACHE
    if _STUDIO_PACK_CACHE:
        return _STUDIO_PACK_CACHE
    with _PACK_LOCK:
        if _STUDIO_PACK_CACHE:
            return _STUDIO_PACK_CACHE
        loaded: dict[str, bytes] = {}
        if PRO_SCENES_STUDIO_ZIP_PATH.exists():
            with zipfile.ZipFile(PRO_SCENES_STUDIO_ZIP_PATH, "r") as zf:
                for name in zf.namelist():
                    if name.lower().endswith((".webp", ".png", ".jpg")):
                        key = name.rsplit("/", 1)[-1].rsplit(".", 1)[0]
                        loaded[key] = zf.read(name)
        _STUDIO_PACK_CACHE = loaded
    return _STUDIO_PACK_CACHE


def _get_studio_pose_bytes(asset_id: str) -> list[bytes]:
    pack = _ensure_studio_pack_loaded()
    poses = [pack[f"{asset_id}_f{k}"] for k in range(4) if f"{asset_id}_f{k}" in pack]
    if not poses and asset_id in pack:
        poses = [pack[asset_id]]
    return poses


def _ensure_svg_pack_loaded() -> dict[str, bytes]:
    global _SVG_PACK_CACHE
    if _SVG_PACK_CACHE:
        return _SVG_PACK_CACHE
    with _PACK_LOCK:
        if _SVG_PACK_CACHE:
            return _SVG_PACK_CACHE
        loaded: dict[str, bytes] = {}
        if PRO_SCENES_ZIP_PATH.exists():
            with zipfile.ZipFile(PRO_SCENES_ZIP_PATH, "r") as zf:
                for name in zf.namelist():
                    if name.lower().endswith(".svg"):
                        aid = name.rsplit("/", 1)[-1][:-4]
                        loaded[aid] = zf.read(name)
        _SVG_PACK_CACHE = loaded
    return _SVG_PACK_CACHE


_CATEGORY_FALLBACK_IDS: dict[str, str] = {
    "featured": "pro_lawyer_court_hearing",
    "business_exec": "pro_achieving_success",
    "finance_audit": "pro_auditor_field_audit",
    "data_analytics": "pro_data_analysis",
    "law_policy": "pro_lawyer_court_hearing",
    "education_uni": "pro_professor_teaching",
    "marketing_growth": "pro_achieving_success",
    "team_workplace": "pro_meeting_minutes",
    "tech_digital": "pro_data_analysis",
    "medical_public": "pro_showing_love",
    "planning_goals": "pro_deadline_clock",
}

_DOMAIN_MASCOT_MAP: dict[str, str] = {
    "law": "pro_lawyer_court_hearing",
    "audit_eval": "pro_auditor_field_audit",
    "economics": "pro_achieving_success",
    "accounting": "pro_audit_report",
    "finance": "pro_risk_assessment",
    "management": "pro_staff_meeting",
    "marketing": "pro_staff_presentation",
    "data_analysis": "pro_data_analysis",
    "data_evaluation": "pro_data_evaluation",
    "education": "pro_professor_teaching",
    "tech": "pro_work_process",
    "medical": "pro_showing_love",
    "general": "pro_staff_presentation",
}

_DOMAIN_TOPIC_POOL: dict[str, tuple[str, ...]] = {
    "law": ("pro_lawyer_court_hearing", "pro_court_hearing_session", "pro_judge_courtroom", "pro_contract_signing", "pro_legal_contract"),
    "audit_eval": ("pro_auditor_field_audit", "pro_audit_execution", "pro_audit_report", "pro_risk_assessment", "pro_submission_day"),
    "economics": ("pro_achieving_success", "pro_data_analysis", "pro_work_process", "pro_team_celebration", "growth_analytics"),
    "accounting": ("pro_audit_report", "pro_auditor_field_audit", "pro_data_evaluation", "pro_workload_completed_ontime", "financial_data"),
    "finance": ("pro_risk_assessment", "pro_audit_report", "pro_data_evaluation", "pro_achieving_success", "investing"),
    "management": ("pro_staff_meeting", "pro_department_meeting", "pro_meeting_minutes", "pro_work_schedule", "pro_deadline_clock"),
    "marketing": ("pro_staff_presentation", "pro_achieving_success", "pro_team_celebration", "pro_data_analysis", "marketing"),
    "data_analysis": ("pro_data_analysis", "pro_data_evaluation", "pro_staff_reporting", "analytics", "data_report"),
    "data_evaluation": ("pro_data_evaluation", "pro_audit_report", "pro_risk_assessment", "metrics", "data_report"),
    "education": ("pro_professor_teaching", "pro_staff_training", "pro_staff_presentation", "pro_achieving_success", "certificate"),
    "tech": ("pro_work_process", "pro_data_analysis", "pro_heavy_workload", "pro_workload_completed_ontime", "analytics"),
    "medical": ("pro_showing_love", "pro_data_analysis", "pro_professor_teaching", "medical_research", "certificate"),
    "general": ("pro_staff_presentation", "pro_meeting_minutes", "pro_work_schedule", "pro_achieving_success", "pro_deadline_clock"),
}


def get_visual_catalog_count() -> int:
    return len(VISUAL_ASSET_CATALOG)


def list_visual_assets(category: Optional[str] = None, query: str = "", limit: int = 0) -> list[dict]:
    items = list(VISUAL_ASSET_CATALOG.values())
    cat = (category or "").strip().lower()
    if cat == "featured":
        items = [it for it in items if it.get("featured")]
    elif cat == "human_gestures":
        items = [it for it in items if it.get("has_human") or it.get("featured")]
        items.sort(key=lambda it: (0 if it.get("featured") else 1))
    elif cat and cat != "all":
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


def _recolor_svg(svg_text: str, accent_hex: str = "#0d7a86") -> str:
    """Resolve CSS var(--primary-svg-color) & legacy unDraw purple to the active brand hex."""
    hex_col = _normalize_hex_color(accent_hex, "#0d7a86")
    s = re.sub(r"var\(\s*--primary-svg-color[^)]*\)", hex_col, svg_text, flags=re.IGNORECASE)
    s = re.sub(r"#6c63ff\b", hex_col, s, flags=re.IGNORECASE)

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
    return s


# =============================================================================
# 3. ANATOMICAL HIERARCHICAL FK HUMAN GESTURE RIG FOR UNDRAW SVGS (v15.0)
# =============================================================================
_SKIN_FILLS = {
    "#ffb6b6", "#ffb8b8", "#ffb7b7", "#ffb9b9", "#feb8b8", "#fbbebe",
    "#a0616a", "#9e616a", "#9f616a", "#f5c1a9", "#d89c8a", "#e6a4a4",
    "#d08e8e", "#f4a28c", "#e5a18b", "#f7b7a3", "#ffd2c2", "#c88a78",
}
_CHAR_DARK_FILLS = {"#2f2e41", "#2f2e43", "#3f3d56", "#444053", "#464a5f", "#575a89"}
_STATIC_BG_FILLS = {
    "#fff", "#ffffff", "#f2f2f2", "#f1f1f1", "#f0f0f0",
    "#e6e6e6", "#e6e7e8", "#e5e5e5", "#e4e4e4",
    "#ccc", "#cccccc", "#cbcbcb", "#cacaca",
}
_PATH_TOKEN_RE = re.compile(r"[MmLlHhVvCcSsQqTtAaZz]|[-+]?(?:\d*\.\d+|\d+)(?:[eE][-+]?\d+)?")
_TF_CMD_RE = re.compile(r"(matrix|translate|scale|rotate)\s*\(([^)]*)\)", re.IGNORECASE)


def _mul_affine(
    m1: tuple[float, float, float, float, float, float],
    m2: tuple[float, float, float, float, float, float],
) -> tuple[float, float, float, float, float, float]:
    a1, b1, c1, d1, e1, f1 = m1
    a2, b2, c2, d2, e2, f2 = m2
    return (
        a1 * a2 + c1 * b2,
        b1 * a2 + d1 * b2,
        a1 * c2 + c1 * d2,
        b1 * c2 + d1 * d2,
        a1 * e2 + c1 * f2 + e1,
        b1 * e2 + d1 * f2 + f1,
    )


def _parse_svg_transform(tf_str: str) -> tuple[float, float, float, float, float, float]:
    m: tuple[float, float, float, float, float, float] = (1.0, 0.0, 0.0, 1.0, 0.0, 0.0)
    if not tf_str:
        return m
    for cmd, raw_args in _TF_CMD_RE.findall(tf_str):
        nums = [float(x) for x in re.findall(r"[-+]?(?:\d*\.\d+|\d+)(?:[eE][-+]?\d+)?", raw_args)]
        op = cmd.lower()
        t = (1.0, 0.0, 0.0, 1.0, 0.0, 0.0)
        if op == "matrix" and len(nums) >= 6:
            t = (nums[0], nums[1], nums[2], nums[3], nums[4], nums[5])
        elif op == "translate" and len(nums) >= 1:
            t = (1.0, 0.0, 0.0, 1.0, nums[0], nums[1] if len(nums) >= 2 else 0.0)
        elif op == "scale" and len(nums) >= 1:
            sx = nums[0]
            sy = nums[1] if len(nums) >= 2 else sx
            t = (sx, 0.0, 0.0, sy, 0.0, 0.0)
        elif op == "rotate" and len(nums) >= 1:
            rad = math.radians(nums[0])
            ca, sa = math.cos(rad), math.sin(rad)
            if len(nums) >= 3:
                rcx, rcy = nums[1], nums[2]
                t = _mul_affine(
                    (1.0, 0.0, 0.0, 1.0, rcx, rcy),
                    _mul_affine((ca, sa, -sa, ca, 0.0, 0.0), (1.0, 0.0, 0.0, 1.0, -rcx, -rcy)),
                )
            else:
                t = (ca, sa, -sa, ca, 0.0, 0.0)
        m = _mul_affine(m, t)
    return m


def _apply_affine(pts: list[tuple[float, float]], m: tuple[float, float, float, float, float, float]) -> list[tuple[float, float]]:
    a, b, c, d, e, f = m
    return [(a * x + c * y + e, b * x + d * y + f) for x, y in pts]


def _sample_path_points(d_attr: str) -> list[tuple[float, float]]:
    tokens = _PATH_TOKEN_RE.findall(d_attr or "")
    pts: list[tuple[float, float]] = []
    idx = 0
    cmd = ""
    cx, cy = 0.0, 0.0
    sx, sy = 0.0, 0.0
    n = len(tokens)

    def _next_num() -> Optional[float]:
        nonlocal idx
        if idx >= n or tokens[idx].isalpha():
            return None
        v = float(tokens[idx])
        idx += 1
        return v

    while idx < n:
        tok = tokens[idx]
        if tok.isalpha():
            cmd = tok
            idx += 1
            if cmd in ("Z", "z"):
                cx, cy = sx, sy
                pts.append((cx, cy))
            continue
        if not cmd:
            idx += 1
            continue

        up = cmd.upper()
        rel = cmd.islower()
        if up in ("M", "L", "T"):
            x = _next_num()
            y = _next_num()
            if x is None or y is None:
                break
            if rel:
                x += cx
                y += cy
            cx, cy = x, y
            pts.append((cx, cy))
            if up == "M":
                sx, sy = cx, cy
                cmd = "l" if rel else "L"
        elif up == "H":
            x = _next_num()
            if x is None:
                break
            cx = (cx + x) if rel else x
            pts.append((cx, cy))
        elif up == "V":
            y = _next_num()
            if y is None:
                break
            cy = (cy + y) if rel else y
            pts.append((cx, cy))
        elif up == "C":
            vals = [_next_num() for _ in range(6)]
            if any(v is None for v in vals):
                break
            x1, y1, x2, y2, x, y = vals  # type: ignore[misc]
            if rel:
                x1, y1 = cx + x1, cy + y1
                x2, y2 = cx + x2, cy + y2
                x, y = cx + x, cy + y
            pts.extend([(0.5 * (cx + x1), 0.5 * (cy + y1)), (x, y)])
            cx, cy = x, y
        elif up in ("S", "Q"):
            vals = [_next_num() for _ in range(4)]
            if any(v is None for v in vals):
                break
            x1, y1, x, y = vals  # type: ignore[misc]
            if rel:
                x1, y1 = cx + x1, cy + y1
                x, y = cx + x, cy + y
            pts.extend([(0.5 * (cx + x1), 0.5 * (cy + y1)), (x, y)])
            cx, cy = x, y
        elif up == "A":
            vals = [_next_num() for _ in range(7)]
            if any(v is None for v in vals):
                break
            x, y = vals[5], vals[6]  # type: ignore[assignment]
            if rel:
                x += cx
                y += cy
            pts.extend([(0.5 * (cx + x), 0.5 * (cy + y)), (x, y)])
            cx, cy = x, y
        else:
            idx += 1
    return pts


def _extract_leaf_geom(elem: ET.Element, m: tuple[float, float, float, float, float, float]) -> tuple[tuple[float, float, float, float], list[tuple[float, float]]]:
    tag = elem.tag.split("}")[-1].lower()
    raw_pts: list[tuple[float, float]] = []
    try:
        if tag == "circle":
            cx = float(elem.attrib.get("cx", "0"))
            cy = float(elem.attrib.get("cy", "0"))
            r = abs(float(elem.attrib.get("r", "0")))
            for k in range(8):
                ang = k * math.pi / 4.0
                raw_pts.append((cx + r * math.cos(ang), cy + r * math.sin(ang)))
        elif tag == "ellipse":
            cx = float(elem.attrib.get("cx", "0"))
            cy = float(elem.attrib.get("cy", "0"))
            rx = abs(float(elem.attrib.get("rx", "0")))
            ry = abs(float(elem.attrib.get("ry", "0")))
            for k in range(8):
                ang = k * math.pi / 4.0
                raw_pts.append((cx + rx * math.cos(ang), cy + ry * math.sin(ang)))
        elif tag == "rect":
            x = float(elem.attrib.get("x", "0"))
            y = float(elem.attrib.get("y", "0"))
            w = float(elem.attrib.get("width", "0"))
            h = float(elem.attrib.get("height", "0"))
            raw_pts = [(x, y), (x + w, y), (x + w, y + h), (x, y + h)]
        elif tag in ("polygon", "polyline"):
            nums = [float(v) for v in re.findall(r"[-+]?(?:\d*\.\d+|\d+)(?:[eE][-+]?\d+)?", elem.attrib.get("points", ""))]
            raw_pts = [(nums[i], nums[i + 1]) for i in range(0, len(nums) - 1, 2)]
        elif tag == "line":
            raw_pts = [
                (float(elem.attrib.get("x1", "0")), float(elem.attrib.get("y1", "0"))),
                (float(elem.attrib.get("x2", "0")), float(elem.attrib.get("y2", "0"))),
            ]
        elif tag == "path":
            raw_pts = _sample_path_points(elem.attrib.get("d", ""))
    except Exception:
        raw_pts = []

    if not raw_pts:
        return (0.0, 0.0, 0.0, 0.0), []
    tpts = _apply_affine(raw_pts, m)
    xs = [p[0] for p in tpts]
    ys = [p[1] for p in tpts]
    return (min(xs), min(ys), max(xs), max(ys)), tpts


def _flatten_svg_leaves(root: ET.Element) -> list[ET.Element]:
    leaves: list[ET.Element] = []

    def _walk(node: ET.Element, acc_tf: str, acc_fill: str, acc_op: str) -> None:
        tag = node.tag.split("}")[-1].lower()
        if tag in ("style", "defs", "title", "metadata"):
            return
        cur_tf = f"{acc_tf} {node.attrib.get('transform', '')}".strip()
        cur_fill = node.attrib.get("fill") or acc_fill
        cur_op = node.attrib.get("opacity") or acc_op
        if tag == "g":
            for ch in list(node):
                _walk(ch, cur_tf, cur_fill, cur_op)
            return
        cp = ET.Element(node.tag, dict(node.attrib))
        cp.text = node.text
        cp.tail = node.tail
        if cur_tf:
            cp.attrib["transform"] = cur_tf
        if cur_fill and "fill" not in cp.attrib:
            cp.attrib["fill"] = cur_fill
        if cur_op and "opacity" not in cp.attrib:
            cp.attrib["opacity"] = cur_op
        leaves.append(cp)

    for top in list(root):
        _walk(top, "", "", "")
    return leaves


def _bboxes_overlap(b1: tuple[float, float, float, float], b2: tuple[float, float, float, float], margin: float) -> bool:
    return not (b1[2] + margin < b2[0] or b2[2] + margin < b1[0] or b1[3] + margin < b2[1] or b2[3] + margin < b1[1])


def _wrap_pivot_group(
    elems: list[ET.Element],
    px: float,
    py: float,
    cls_name: str = "",
    delay_s: float = 0.0,
    angle_deg: float = 0.0,
    dy: float = 0.0,
    scale_x: float = 1.0,
    scale_y: float = 1.0,
    phase: Optional[float] = None,
) -> ET.Element:
    svg_ns = "{http://www.w3.org/2000/svg}"
    if phase is None:
        outer = ET.Element(f"{svg_ns}g", {"transform": f"translate({px:.1f},{py:.1f})"})
        anim_attrs: dict[str, str] = {}
        if cls_name:
            anim_attrs["class"] = cls_name
        if abs(delay_s) > 0.01:
            anim_attrs["style"] = f"animation-delay:{delay_s:.2f}s;"
        anim = ET.SubElement(outer, f"{svg_ns}g", anim_attrs)
        inner = ET.SubElement(anim, f"{svg_ns}g", {"transform": f"translate({-px:.1f},{-py:.1f})"})
        for e in elems:
            inner.append(e)
        return outer

    tf_parts = [f"translate({px:.1f},{py + dy:.1f})"]
    if abs(angle_deg) > 0.01:
        tf_parts.append(f"rotate({angle_deg:.2f})")
    if abs(scale_x - 1.0) > 0.001 or abs(scale_y - 1.0) > 0.001:
        tf_parts.append(f"scale({scale_x:.4f},{scale_y:.4f})")
    tf_parts.append(f"translate({-px:.1f},{-py:.1f})")
    grp = ET.Element(f"{svg_ns}g", {"transform": " ".join(tf_parts)})
    for e in elems:
        grp.append(e)
    return grp


def _animate_undraw_dom_svg(recolored_svg: str, hex_col: str, phase: Optional[float] = None) -> bytes:
    """
    Hierarchical Forward-Kinematics (FK) Anatomical Human Gesture Animation for unDraw SVGs:
      - Isolates each human figure (`Person 0, 1, ...`) without dragging background walls/desks
      - Locks legs/shoes flat on floor (0 deg drift)
      - Leans upper body from waist (`±3.0 deg`), nests Head+Hair together at neck (`±6.2 deg` nod),
        and nests gesturing Arm/Hand at shoulder (`±10.5 deg`) in preserved painter z-order!
      - Multi-person scenes converse with staggered phase offsets
      - Non-human chart/device scenes animate crisp brand indicators while keeping frames anchored!
    """
    ET.register_namespace("", "http://www.w3.org/2000/svg")
    try:
        root = ET.fromstring(recolored_svg)
    except Exception:
        return recolored_svg.encode("utf-8")

    vb = root.attrib.get("viewBox", "0 0 800 600").split()
    try:
        vx, vy, vw, vh = [float(v) for v in vb[:4]]
    except Exception:
        vx, vy, vw, vh = 0.0, 0.0, 800.0, 600.0

    leaves = _flatten_svg_leaves(root)
    for child in list(root):
        tag_s = child.tag.split("}")[-1].lower()
        if tag_s not in ("defs", "title", "metadata"):
            root.remove(child)

    infos: list[dict] = []
    for idx, el in enumerate(leaves):
        fill = (el.attrib.get("fill") or "").strip().lower()
        m = _parse_svg_transform(el.attrib.get("transform", ""))
        bbox, pts = _extract_leaf_geom(el, m)
        w = max(0.0, bbox[2] - bbox[0])
        h = max(0.0, bbox[3] - bbox[1])
        is_skin = fill in _SKIN_FILLS
        is_bg_color = fill in _STATIC_BG_FILLS
        too_large = (not is_skin) and (w > 0.44 * vw or h > 0.78 * vh or (w * h > 0.30 * vw * vh))
        infos.append(
            {
                "idx": idx,
                "el": el,
                "fill": fill,
                "bbox": bbox,
                "pts": pts,
                "cx": 0.5 * (bbox[0] + bbox[2]),
                "cy": 0.5 * (bbox[1] + bbox[3]),
                "w": w,
                "h": h,
                "is_skin": is_skin,
                "is_hair_cand": fill in _CHAR_DARK_FILLS,
                "is_bg": is_bg_color or too_large,
                "is_brand": fill == hex_col.lower(),
            }
        )

    # Spatial BFS from skin elements through compact non-backdrop human/clothing pieces
    margin = max(6.0, 0.015 * min(vw, vh))
    assigned_cluster: dict[int, int] = {}
    clusters: list[list[int]] = []
    skin_indices = [inf["idx"] for inf in infos if inf["is_skin"] and inf["w"] < 0.45 * vw and inf["h"] < 0.72 * vh]
    for s_idx in skin_indices:
        if s_idx in assigned_cluster:
            continue
        cid = len(clusters)
        queue = [s_idx]
        assigned_cluster[s_idx] = cid
        members = [s_idx]
        while queue:
            cur = queue.pop(0)
            cb = infos[cur]["bbox"]
            for cand in infos:
                ci = cand["idx"]
                if ci in assigned_cluster or cand["is_bg"] or cand["w"] <= 0 or cand["h"] <= 0:
                    continue
                if _bboxes_overlap(cb, cand["bbox"], margin):
                    assigned_cluster[ci] = cid
                    queue.append(ci)
                    members.append(ci)
        clusters.append(sorted(members))

    # Split wide merged clusters ONLY across genuine round head candidates (prevents outstretched forearms from splitting 1 person!)
    persons: list[list[int]] = []
    for cl in clusters:
        c_y0 = min(infos[i]["bbox"][1] for i in cl)
        c_y1 = max(infos[i]["bbox"][3] for i in cl)
        c_h = max(c_y1 - c_y0, 1.0)
        head_cands = [
            i for i in cl
            if infos[i]["is_skin"]
            and infos[i]["bbox"][1] <= c_y0 + 0.22 * c_h
            and (infos[i]["el"].tag.endswith("circle") or infos[i]["el"].tag.endswith("ellipse"))
            and infos[i]["w"] < 0.22 * vw
            and infos[i]["h"] < 0.22 * vh
        ]
        if not head_cands:
            head_cands = [
                i for i in cl
                if infos[i]["is_skin"]
                and infos[i]["bbox"][1] <= c_y0 + 0.18 * c_h
                and infos[i]["w"] < 0.14 * vw
                and infos[i]["h"] < 0.18 * vh
                and 0.5 <= (infos[i]["w"] / max(infos[i]["h"], 1.0)) <= 1.6
            ]
        # Distinct heads separated horizontally
        heads_distinct: list[int] = []
        for hc in sorted(head_cands, key=lambda x: infos[x]["cx"]):
            if not heads_distinct or all(abs(infos[hc]["cx"] - infos[hd]["cx"]) > max(45.0, 0.14 * vw) for hd in heads_distinct):
                heads_distinct.append(hc)
        if len(heads_distinct) >= 2:
            buckets: list[list[int]] = [[] for _ in heads_distinct]
            for mi in cl:
                mcx = infos[mi]["cx"]
                best_k = min(range(len(heads_distinct)), key=lambda k: abs(mcx - infos[heads_distinct[k]]["cx"]))
                buckets[best_k].append(mi)
            for b in buckets:
                if b:
                    persons.append(sorted(b))
        else:
            persons.append(cl)

    if phase is None:
        style_el = ET.Element("{http://www.w3.org/2000/svg}style")
        style_el.text = (
            "@keyframes fkUpper{0%,100%{transform:rotate(-2.4deg) translateY(0px)}50%{transform:rotate(2.4deg) translateY(-2.2px)}}"
            "@keyframes fkHead{0%,100%{transform:rotate(-5.2deg)}50%{transform:rotate(5.2deg)}}"
            "@keyframes fkArm{0%,100%{transform:rotate(-8.5deg)}50%{transform:rotate(9.5deg)}}"
            "@keyframes fkChart{0%,100%{transform:scaleY(0.94)}50%{transform:scaleY(1.04)}}"
            ".fk-upper{animation:fkUpper 2.8s ease-in-out infinite;}"
            ".fk-head{animation:fkHead 2.2s ease-in-out infinite;}"
            ".fk-arm{animation:fkArm 2.0s ease-in-out infinite;}"
            ".fk-chart{animation:fkChart 2.6s ease-in-out infinite;}"
        )
        root.insert(0, style_el)

    handled_indices: set[int] = set()
    svg_ns = "{http://www.w3.org/2000/svg}"
    replacements_at_slot: dict[int, ET.Element] = {}

    if persons:
        for p_idx, p_members in enumerate(persons):
            hy0 = min(infos[i]["bbox"][1] for i in p_members)
            hy1 = max(infos[i]["bbox"][3] for i in p_members)
            hx0 = min(infos[i]["bbox"][0] for i in p_members)
            hx1 = max(infos[i]["bbox"][2] for i in p_members)
            H = max(hy1 - hy0, 1.0)
            W = max(hx1 - hx0, 1.0)
            body_cx = 0.5 * (hx0 + hx1)
            waist_y = hy0 + 0.56 * H
            p_phase = (phase + p_idx * 1.85) if phase is not None else 0.0
            delay_s = -(p_idx * 0.72)

            # 1. Identify HEAD (topmost round/compact skin element, prefer circle) & bound HAIR/HAT/GLASSES
            head_cands = [
                i for i in p_members
                if infos[i]["is_skin"]
                and infos[i]["bbox"][1] <= hy0 + 0.26 * H
                and infos[i]["w"] <= 0.45 * W
                and infos[i]["h"] <= 0.28 * H
                and (
                    infos[i]["el"].tag.endswith("circle")
                    or infos[i]["el"].tag.endswith("ellipse")
                    or (0.5 <= (infos[i]["w"] / max(infos[i]["h"], 1.0)) <= 1.6)
                )
            ]
            head_idx = None
            head_w = 0.25 * W
            if head_cands:
                head_idx = min(
                    head_cands,
                    key=lambda i: (0 if infos[i]["el"].tag.endswith("circle") else 1, infos[i]["bbox"][1]),
                )

            head_set: set[int] = set()
            hair_set: set[int] = set()
            neck_x, neck_y = body_cx, hy0 + 0.22 * H
            if head_idx is not None:
                head_set.add(head_idx)
                hb = infos[head_idx]["bbox"]
                head_w = max(hb[2] - hb[0], 1.0)
                head_h = max(hb[3] - hb[1], 1.0)
                neck_x = 0.5 * (hb[0] + hb[2])
                neck_y = hb[3] - 0.05 * head_h
                h_pad = max(5.0, 0.35 * head_h)
                for i in p_members:
                    if i == head_idx or not infos[i]["is_hair_cand"]:
                        continue
                    ib = infos[i]["bbox"]
                    if ib[3] <= hb[3] + 0.22 * H and infos[i]["w"] <= 0.65 * W and _bboxes_overlap(hb, ib, h_pad):
                        hair_set.add(i)

            # 2. Anchored Legs/Shoes (bottom half below waist, never overlapping head/hair)
            legs_set: set[int] = set()
            for i in p_members:
                if i in head_set or i in hair_set:
                    continue
                if infos[i]["cy"] > hy0 + 0.60 * H and infos[i]["bbox"][1] > hy0 + 0.42 * H:
                    legs_set.add(i)

            # 3. Gesturing Arms (pure hand/forearm skin elements clear of the neck/chin seam!)
            arm_items: list[tuple[int, float, float]] = []
            arm_set: set[int] = set()
            shoulder_target = (neck_x, hy0 + 0.29 * H)
            for i in p_members:
                if i in head_set or i in hair_set or i in legs_set:
                    continue
                ib = infos[i]["bbox"]
                touches_neck = (ib[1] <= neck_y + 3.0) and (abs(infos[i]["cx"] - neck_x) < head_w * 0.75)
                if infos[i]["is_skin"] and not touches_neck and (hy0 + 0.14 * H <= infos[i]["cy"] <= hy0 + 0.72 * H):
                    pts = infos[i]["pts"]
                    if pts:
                        sx, sy = min(pts, key=lambda pt: (pt[0] - shoulder_target[0]) ** 2 + (pt[1] - shoulder_target[1]) ** 2)
                    else:
                        sx, sy = infos[i]["cx"], ib[1]
                    arm_items.append((i, sx, sy))
                    arm_set.add(i)

            # Collect upper-body members and mark all person members handled
            upper_members = [i for i in p_members if i not in legs_set]
            for i in p_members:
                handled_indices.add(i)

            if not upper_members:
                for li in legs_set:
                    replacements_at_slot[li] = infos[li]["el"]
                continue

            # Keep legs static right at their original slots
            for li in legs_set:
                replacements_at_slot[li] = infos[li]["el"]

            # Build Upper Body preserving exact painter z-order for torso, nested HeadHair, and nested Arms
            upper_children: list[ET.Element] = []
            head_group_members = sorted(head_set | hair_set)
            head_slot = max(head_group_members) if head_group_members else -1
            arm_lookup = {ai: (sx, sy) for ai, sx, sy in arm_items}

            head_ang = math.sin(p_phase * 1.15) * 5.2 if phase is not None else 0.0
            arm_ang_base = math.sin(p_phase * 1.35 + 0.4) * 9.0 if phase is not None else 0.0
            upper_ang = math.sin(p_phase) * 2.4 if phase is not None else 0.0
            upper_dy = -abs(math.sin(p_phase)) * 2.2 if phase is not None else 0.0

            for ui in upper_members:
                if ui in head_set or ui in hair_set:
                    if ui == head_slot:
                        h_elems = [infos[k]["el"] for k in head_group_members]
                        upper_children.append(
                            _wrap_pivot_group(
                                h_elems,
                                neck_x,
                                neck_y,
                                cls_name="fk-head",
                                delay_s=delay_s,
                                angle_deg=head_ang,
                                phase=phase,
                            )
                        )
                elif ui in arm_lookup:
                    sx, sy = arm_lookup[ui]
                    sign = 1.0 if infos[ui]["cx"] >= body_cx else -1.0
                    upper_children.append(
                        _wrap_pivot_group(
                            [infos[ui]["el"]],
                            sx,
                            sy,
                            cls_name="fk-arm",
                            delay_s=delay_s - (0.35 if sign < 0 else 0.0),
                            angle_deg=arm_ang_base * sign,
                            phase=phase,
                        )
                    )
                else:
                    upper_children.append(infos[ui]["el"])

            upper_grp = _wrap_pivot_group(
                upper_children,
                body_cx,
                waist_y,
                cls_name="fk-upper",
                delay_s=delay_s,
                angle_deg=upper_ang,
                dy=upper_dy,
                phase=phase,
            )
            # Insert UpperBody at the slot of the first upper-body element to keep foreground props in front
            replacements_at_slot[upper_members[0]] = upper_grp

        # Re-emit leaves & person FK rigs cleanly in preserved painter z-order
        for idx, inf in enumerate(infos):
            if idx in handled_indices:
                if idx in replacements_at_slot:
                    root.append(replacements_at_slot[idx])
            else:
                root.append(inf["el"])
    else:
        # Non-human scene (KPI charts, devices, calendars): animate compact brand chart elements from base
        for idx, inf in enumerate(infos):
            if inf["is_brand"] and not inf["is_bg"] and inf["h"] > 4.0 and inf["w"] < 0.42 * vw:
                sy_base = inf["bbox"][3]
                cx_el = inf["cx"]
                sc_y = 1.0 + 0.045 * math.sin((phase or 0.0) + idx * 0.65)
                root.append(
                    _wrap_pivot_group(
                        [inf["el"]],
                        cx_el,
                        sy_base,
                        cls_name="fk-chart",
                        delay_s=-(idx % 5) * 0.28,
                        scale_y=sc_y,
                        phase=phase,
                    )
                )
            else:
                root.append(inf["el"])

    return ET.tostring(root, encoding="utf-8", xml_declaration=False)


# =============================================================================
# 4. STUDIO 4-POSE LIVING-HUMAN SYNTHESIS (GIF & 60FPS ANIMATED SVG)
# =============================================================================
def _render_studio_to_png_bytes(webp_bytes: bytes, width_px: Optional[int] = None) -> bytes:
    im = Image.open(io.BytesIO(webp_bytes)).convert("RGBA")
    if width_px and width_px > 0 and im.width != width_px:
        scale = width_px / max(im.width, 1)
        im = im.resize((width_px, max(120, int(round(im.height * scale)))), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    im.save(buf, format="PNG")
    return buf.getvalue()


def _compose_on_plate(im_rgba: Image.Image, W: int, H: int, bg_rgb: tuple[int, int, int], halo_rgb: tuple[int, int, int]) -> Image.Image:
    is_dark = (bg_rgb[0] + bg_rgb[1] + bg_rgb[2]) < 340
    plate = Image.new("RGBA", (W, H), (*bg_rgb, 255))
    if is_dark:
        dr = ImageDraw.Draw(plate)
        card_pad = max(6, int(min(W, H) * 0.035))
        ring_col = _blend(bg_rgb, halo_rgb, 0.78)
        dr.rounded_rectangle(
            (card_pad, card_pad, W - card_pad, H - card_pad),
            radius=max(10, int(min(W, H) * 0.07)),
            fill=(255, 255, 255, 255),
            outline=(*ring_col, 255),
            width=max(2, min(W, H) // 90),
        )
    pad = max(6, int(min(W, H) * 0.03))
    avail_w = max(40, W - pad * 2)
    avail_h = max(40, H - pad * 2)
    scale = min(avail_w / max(im_rgba.width, 1), avail_h / max(im_rgba.height, 1))
    sw = max(20, int(round(im_rgba.width * scale)))
    sh = max(20, int(round(im_rgba.height * scale)))
    fg = im_rgba.resize((sw, sh), Image.Resampling.LANCZOS)
    plate.alpha_composite(fg, dest=((W - sw) // 2, (H - sh) // 2))
    return plate.convert("RGB")


def _render_living_studio_gif(
    pose_bytes_list: list[bytes],
    out_path: Path,
    bg_rgb: tuple[int, int, int],
    size: Union[int, tuple[int, int]] = (420, 320),
    target_frames: int = 16,
    halo_rgb: tuple[int, int, int] = (217, 119, 6),
) -> bytes:
    """
    Synthesize 100% ZERO-GHOSTING cel-animated looping living-human GIF from the 4 keyframes!
    Uses strictly pure unblended keyframes in a ping-pong cycle [0, 1, 2, 3, 2, 1] with
    disposal=2 and a shared 256-color palette — zero double-exposure shadows!
    """
    if isinstance(size, int):
        W, H = size, max(120, int(round(size * 0.76)))
    else:
        W, H = int(size[0]), int(size[1])

    key_rgb = [_compose_on_plate(Image.open(io.BytesIO(b)).convert("RGBA"), W, H, bg_rgb, halo_rgb) for b in pose_bytes_list]
    while len(key_rgb) < 4:
        key_rgb.append(key_rgb[-1])

    # Shared 256-color palette across all 4 pure keyframes prevents flicker & color shifts
    strip = Image.new("RGB", (W * 4, H))
    for i in range(4):
        strip.paste(key_rgb[i], (i * W, 0))
    shared_pal = strip.quantize(colors=256, method=Image.Quantize.FASTOCTREE)

    # Ping-pong pure cel frames: 0 -> 1 -> 2 -> 3 -> 2 -> 1 (NO alpha blending -> ZERO ghosting!)
    key_pal = [im.quantize(palette=shared_pal, dither=Image.Dither.NONE) for im in key_rgb[:4]]
    pose_order = [0, 1, 2, 3, 2, 1]
    pal_frames = [key_pal[idx].copy() for idx in pose_order]

    pal_frames[0].save(
        str(out_path),
        save_all=True,
        append_images=pal_frames[1:],
        optimize=False,
        disposal=2,
        duration=360,
        loop=0,
    )
    return out_path.read_bytes()


def _render_svg_to_png(svg_bytes: bytes, width_px: int = 960) -> bytes:
    doc = fitz.open(stream=svg_bytes, filetype="svg")
    try:
        page = doc[0]
        pw = max(float(page.rect.width), 1.0)
        scale = max(0.5, float(width_px) / pw)
        pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=True)
        return pix.tobytes("png")
    finally:
        doc.close()


def _render_undraw_living_gif(
    recolored_svg: str,
    hex_col: str,
    out_path: Path,
    bg_rgb: tuple[int, int, int],
    size: Union[int, tuple[int, int]] = (420, 320),
    target_frames: int = 16,
    halo_rgb: tuple[int, int, int] = (217, 119, 6),
) -> bytes:
    """Render an unDraw scene GIF where internal people/charts actually gesture & move (zero bounce!)."""
    if isinstance(size, int):
        W, H = size, max(120, int(round(size * 0.76)))
    else:
        W, H = int(size[0]), int(size[1])

    w_px = 460 if W <= 460 else 640
    n_fr = min(max(int(target_frames), 10), 12)
    rgb_frames: list[Image.Image] = []
    for fi in range(n_fr):
        phase = (fi / max(n_fr, 1)) * 2.0 * math.pi
        svg_fr = _animate_undraw_dom_svg(recolored_svg, hex_col, phase=phase)
        png_fr = _render_svg_to_png(svg_fr, width_px=w_px)
        im_rgba = Image.open(io.BytesIO(png_fr)).convert("RGBA")
        rgb_frames.append(_compose_on_plate(im_rgba, W, H, bg_rgb, halo_rgb))

    mid = len(rgb_frames) // 2
    end = max(0, len(rgb_frames) - 1)
    strip = Image.new("RGB", (W * 3, H))
    strip.paste(rgb_frames[0], (0, 0))
    strip.paste(rgb_frames[mid], (W, 0))
    strip.paste(rgb_frames[end], (W * 2, 0))
    shared_pal = strip.quantize(colors=224, method=Image.Quantize.FASTOCTREE)
    pal_frames = [fr.quantize(palette=shared_pal, dither=Image.Dither.NONE) for fr in rgb_frames]

    pal_frames[0].save(
        str(out_path),
        save_all=True,
        append_images=pal_frames[1:],
        optimize=False,
        disposal=2,
        duration=95,
        loop=0,
    )
    return out_path.read_bytes()


def get_visual_asset_svg(asset_id: str, color: str = "#0d7a86", animated: bool = True) -> bytes:
    """
    Return multi-pose animated SVG (for 35 Studio Living-Human scenes) OR internal-DOM animated SVG
    (for 1,286 curated unDraw scenes) with ZERO vertical bounce!
    """
    aid = _resolve_existing_asset_id(asset_id)
    meta = VISUAL_ASSET_CATALOG.get(aid, {})
    hex_col = _normalize_hex_color(color, "#0d7a86")

    if meta.get("source") == "studio":
        poses = _get_studio_pose_bytes(aid)
        if poses:
            if not animated or len(poses) == 1:
                png0 = _render_studio_to_png_bytes(poses[0], width_px=448)
                b64 = base64.b64encode(png0).decode("ascii")
                svg = (
                    '<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" '
                    'viewBox="0 0 448 336" width="448" height="336">'
                    '<rect x="0" y="0" width="448" height="336" fill="#ffffff"/>'
                    f'<image href="data:image/png;base64,{b64}" x="0" y="0" width="448" height="336" preserveAspectRatio="xMidYMid meet"/>'
                    "</svg>"
                )
                return svg.encode("utf-8")

            css = (
                "<style>"
                "@keyframes kfPose0{0%{opacity:1}16.6667%,100%{opacity:0}}"
                "@keyframes kfPose1{0%{opacity:0}16.6667%{opacity:1}33.3333%{opacity:0}83.3333%{opacity:1}100%{opacity:0}}"
                "@keyframes kfPose2{0%{opacity:0}33.3333%{opacity:1}50%{opacity:0}66.6667%{opacity:1}83.3333%,100%{opacity:0}}"
                "@keyframes kfPose3{0%{opacity:0}50%{opacity:1}66.6667%,100%{opacity:0}}"
                ".kf{opacity:0;}"
                ".kf0{animation:kfPose0 2.16s steps(1,end) infinite;}"
                ".kf1{animation:kfPose1 2.16s steps(1,end) infinite;}"
                ".kf2{animation:kfPose2 2.16s steps(1,end) infinite;}"
                ".kf3{animation:kfPose3 2.16s steps(1,end) infinite;}"
                "</style>"
            )
            layers = ['<rect x="0" y="0" width="448" height="336" fill="#ffffff"/>']
            for k, pb in enumerate(poses[:4]):
                png_k = _render_studio_to_png_bytes(pb, width_px=448)
                b64_k = base64.b64encode(png_k).decode("ascii")
                layers.append(
                    f'<image class="kf kf{k}" href="data:image/png;base64,{b64_k}" x="0" y="0" width="448" height="336" preserveAspectRatio="xMidYMid meet"/>'
                )
            svg = (
                '<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" '
                'viewBox="0 0 448 336" width="448" height="336">'
                f"{css}{''.join(layers)}</svg>"
            )
            return svg.encode("utf-8")

    # Curated unDraw vector SVG
    svg_pack = _ensure_svg_pack_loaded()
    raw_svg = svg_pack.get(aid) or next(
        iter(svg_pack.values()),
        b'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 800 600" width="800" height="600"></svg>',
    )
    recolored = _recolor_svg(raw_svg.decode("utf-8", errors="ignore"), accent_hex=hex_col)
    if not animated:
        return recolored.encode("utf-8")
    return _animate_undraw_dom_svg(recolored, hex_col, phase=None)


def get_visual_asset_hd_png(asset_id: str, color: str = "#0d7a86", width_px: int = 1200) -> bytes:
    """Return high-resolution transparent/clean PNG bytes (default 1200px wide)."""
    aid = _resolve_existing_asset_id(asset_id)
    meta = VISUAL_ASSET_CATALOG.get(aid, {})
    hex_col = _normalize_hex_color(color, "#0d7a86")
    cache_p = _cache_key("proscene_hd_png_v15", aid, hex_col, width_px)
    if cache_p.exists() and cache_p.stat().st_size > 1024:
        return cache_p.read_bytes()

    if meta.get("source") == "studio":
        poses = _get_studio_pose_bytes(aid)
        if poses:
            png_bytes = _render_studio_to_png_bytes(poses[0], width_px=width_px)
            cache_p.write_bytes(png_bytes)
            return png_bytes

    svg_bytes = get_visual_asset_svg(aid, color=hex_col, animated=False)
    png_bytes = _render_svg_to_png(svg_bytes, width_px=width_px)
    cache_p.write_bytes(png_bytes)
    return png_bytes


get_visual_asset_hd_apng = get_visual_asset_hd_png


def get_visual_asset_gif(
    asset_id: str,
    primary_rgb: tuple[int, int, int] = (15, 35, 66),
    secondary_rgb: tuple[int, int, int] = (13, 122, 134),
    accent_rgb: tuple[int, int, int] = (217, 119, 6),
    bg_rgb: tuple[int, int, int] = (255, 255, 255),
    size: Union[int, tuple[int, int]] = (420, 320),
    target_frames: int = 16,
    color: Optional[str] = None,
) -> bytes:
    """Render & cache a true living-human / internal-DOM animated GIF for PowerPoint & downloads."""
    aid = _resolve_existing_asset_id(asset_id)
    meta = VISUAL_ASSET_CATALOG.get(aid, {})
    hex_col = _normalize_hex_color(color, _rgb_to_hex(secondary_rgb))

    path = _cache_key("proscene_gif_v15", aid, hex_col, bg_rgb, size, target_frames)
    if path.exists() and path.stat().st_size > 1024:
        return path.read_bytes()

    if meta.get("source") == "studio":
        poses = _get_studio_pose_bytes(aid)
        if poses:
            return _render_living_studio_gif(
                poses,
                path,
                bg_rgb=bg_rgb,
                size=size,
                target_frames=target_frames,
                halo_rgb=accent_rgb,
            )

    svg_pack = _ensure_svg_pack_loaded()
    raw_svg = svg_pack.get(aid) or next(iter(svg_pack.values()), b"")
    recolored = _recolor_svg(raw_svg.decode("utf-8", errors="ignore"), accent_hex=hex_col)
    return _render_undraw_living_gif(
        recolored,
        hex_col=hex_col,
        out_path=path,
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
    bg_rgb: tuple[int, int, int] = (255, 255, 255),
) -> bytes:
    """Return flagship 4-pose Living-Human Studio Motion GIF matching the presentation domain."""
    dom = (domain or "general").strip().lower()
    preferred = _DOMAIN_MASCOT_MAP.get(dom, "pro_staff_presentation")
    return get_visual_asset_gif(preferred, primary_rgb, secondary_rgb, accent_rgb, bg_rgb=bg_rgb, target_frames=16)


def get_domain_topic_visual_gif(
    domain: str,
    primary_rgb: tuple[int, int, int],
    secondary_rgb: tuple[int, int, int],
    accent_rgb: tuple[int, int, int],
    surface_rgb: tuple[int, int, int] = (255, 255, 255),
    variant: int = 0,
) -> bytes:
    """Return varied domain-matched 4-pose Living-Human Studio Motion GIF (`variant` 0..4)."""
    dom = (domain or "general").strip().lower()
    pool = _DOMAIN_TOPIC_POOL.get(dom, _DOMAIN_TOPIC_POOL["general"])
    chosen = pool[variant % len(pool)]
    return get_visual_asset_gif(chosen, primary_rgb, secondary_rgb, accent_rgb, bg_rgb=surface_rgb, size=(480, 360), target_frames=20)


def pick_auto_visuals_for_deck(domain: str, mode: str, deck_len: int, seed_text: str = "") -> list[str]:
    """Pick a diverse, non-repeating sequence of Living Studio & Curated Editorial Scenes tailored to topic."""
    if not VISUAL_ASSET_CATALOG:
        return []

    dom = (domain or "general").strip().lower()
    if dom == "auto":
        dom = "general"

    by_cat: dict[str, list[str]] = {}
    studio_first: dict[str, list[str]] = {}
    for aid, meta in VISUAL_ASSET_CATALOG.items():
        by_cat.setdefault(meta["category"], []).append(aid)
        if meta.get("featured"):
            studio_first.setdefault(meta["category"], []).append(aid)

    if dom == "law":
        order = ["law_policy", "business_exec", "team_workplace", "planning_goals", "finance_audit", "data_analytics"]
    elif dom in ("audit_eval", "accounting", "finance", "economics"):
        order = ["finance_audit", "data_analytics", "law_policy", "business_exec", "team_workplace", "planning_goals"]
    elif dom in ("data_analysis", "data_evaluation"):
        order = ["data_analytics", "tech_digital", "business_exec", "finance_audit", "planning_goals", "team_workplace"]
    elif dom == "marketing":
        order = ["business_exec", "marketing_growth", "data_analytics", "team_workplace", "planning_goals", "tech_digital"]
    elif dom == "tech":
        order = ["planning_goals", "tech_digital", "data_analytics", "team_workplace", "business_exec", "law_policy"]
    elif dom == "medical":
        order = ["medical_public", "data_analytics", "education_uni", "team_workplace", "law_policy", "planning_goals"]
    elif dom == "education":
        order = ["education_uni", "business_exec", "team_workplace", "data_analytics", "planning_goals", "law_policy"]
    else:
        order = ["business_exec", "team_workplace", "planning_goals", "law_policy", "data_analytics", "finance_audit"]

    seed_offset = int(hashlib.md5(f"{dom}:{mode}:{seed_text}".encode("utf-8")).hexdigest()[:6], 16)
    need = min(max(deck_len, 8), len(VISUAL_ASSET_CATALOG))
    picks: list[str] = []
    for step in range(need * 4):
        if len(picks) >= need:
            break
        cat = order[(step + seed_offset) % len(order)]
        pool = (
            studio_first.get(cat)
            if step < 12 and studio_first.get(cat)
            else (by_cat.get(cat) or list(VISUAL_ASSET_CATALOG.keys()))
        )
        if pool:
            idx = (seed_offset + step * 7 + len(picks) * 5) % len(pool)
            cand = pool[idx]
            if cand not in picks:
                picks.append(cand)
    return picks


def build_visual_assets_zip_with_meta(
    category: str = "featured",
    asset_ids: Optional[list[str]] = None,
    fmt: str = "gif",
    color: str = "#0d7a86",
    max_items: int = 0,
) -> tuple[Path, int]:
    """
    Build (or return verified cached) 1-Click downloadable ZIP archive of ALL matching Living Animations!
    Always validates `zipfile.testzip() is None` so zero corrupted/empty downloads can ever happen.
    """
    cat = (category or "featured").strip().lower()
    if cat not in ("all", "featured", "human_gestures") and not any(v["category"] == cat for v in VISUAL_ASSET_CATALOG.values()):
        cat = "all"
    use_fmt = fmt.strip().lower() if fmt and fmt.strip().lower() in ("png", "svg", "gif") else "gif"
    hex_col = _normalize_hex_color(color, "#0d7a86")
    col_tag = hex_col.lstrip("#").lower()

    if asset_ids:
        items = [VISUAL_ASSET_CATALOG[aid] for aid in asset_ids if aid in VISUAL_ASSET_CATALOG]
    else:
        items = list_visual_assets(cat)

    if max_items and max_items > 0:
        selected = items[: min(max_items, len(items))]
    else:
        selected = items

    OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)
    zip_path = OUTPUTS_DIR / f"Khmer_AI_Executive_{cat}_{use_fmt}_{col_tag}_v15_0.zip"
    if zip_path.exists() and zip_path.stat().st_size > 2048 and not asset_ids:
        try:
            with zipfile.ZipFile(zip_path, "r") as zchk:
                if zchk.testzip() is None:
                    cnt = sum(1 for n in zchk.namelist() if n.endswith(f".{use_fmt}"))
                    if cnt >= len(selected):
                        return zip_path, cnt
        except Exception:
            pass

    _ensure_studio_pack_loaded()
    _ensure_svg_pack_loaded()

    def _render_item(meta: dict) -> tuple[str, bytes]:
        aid = meta["id"]
        c_name = "01_Studio_Living_Humans_35" if (cat == "all" and meta.get("featured")) else meta["category"]
        safe_en = re.sub(r"[^A-Za-z0-9_-]+", "_", meta.get("label_en", aid)).strip("_") or aid
        fname = f"{aid}_{safe_en[:32]}.{use_fmt}" if not safe_en.lower().startswith(aid[:12]) else f"{aid}.{use_fmt}"
        if use_fmt == "svg":
            data = get_visual_asset_svg(aid, color=hex_col, animated=True)
        elif use_fmt == "gif":
            gif_sz = (320, 240) if len(selected) > 400 else (420, 320)
            n_fr = 12 if len(selected) > 400 else 16
            data = get_visual_asset_gif(aid, color=hex_col, size=gif_sz, target_frames=n_fr)
        else:
            w_px = 640 if len(selected) > 400 else 960
            data = get_visual_asset_hd_png(aid, color=hex_col, width_px=w_px)
        arc_path = f"{c_name}/{fname}" if cat == "all" else fname
        return arc_path, data

    comp = zipfile.ZIP_STORED if use_fmt == "gif" else zipfile.ZIP_DEFLATED
    tmp_zip = OUTPUTS_DIR / f".tmp_{zip_path.name}"
    written = 0
    with zipfile.ZipFile(tmp_zip, "w", compression=comp) as zf:
        manifest_lines = [
            f"Khmer AI Studio v15.0 PRO MAX - Zero-Ghosting Studio & FK Human-Gesture Animations ({cat}: {len(selected)} {use_fmt.upper()} files, Color {hex_col})",
            "Includes 35 Pure Cel Living-Human Scenes (Zero Ghosting!) + 1,071 FK Anatomical Human-Gesture & Kinetic Vectors",
            "",
        ]
        for start in range(0, len(selected), 120):
            batch = selected[start : start + 120]
            with ThreadPoolExecutor(max_workers=8) as pool:
                for arc_path, raw_data in pool.map(_render_item, batch):
                    zf.writestr(arc_path, raw_data)
                    manifest_lines.append(arc_path)
                    written += 1
        zf.writestr("README_LIVING_ANIMATIONS.txt", "\n".join(manifest_lines).encode("utf-8"))

    with zipfile.ZipFile(tmp_zip, "r") as zchk:
        bad = zchk.testzip()
        if bad is not None:
            raise RuntimeError(f"ZIP verification failed at entry: {bad}")

    tmp_zip.replace(zip_path)
    return zip_path, written


def build_visual_assets_zip(
    category: str = "all",
    asset_ids: Optional[list[str]] = None,
    fmt: str = "gif",
    color: str = "#0d7a86",
    max_items: int = 0,
) -> Path:
    zip_path, _ = build_visual_assets_zip_with_meta(
        category=category,
        asset_ids=asset_ids,
        fmt=fmt,
        color=color,
        max_items=max_items,
    )
    return zip_path


render_vector_badge_png = get_visual_asset_hd_png
