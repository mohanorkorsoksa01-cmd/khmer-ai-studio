"""
Domain-Specific Animated Mascots, Animated Topic Visuals & Modernized Khmer Motifs v4.0
=======================================================================================
100% Free Forever, Offline-Ready, Zero External URL Dependencies!

Generates high-resolution, 2x supersampled anti-aliased visual assets cached to disk:
  1. Animated Cartoon Mascots (`តុក្កតា Animation` — looping animated `.gif` files that play
     natively inside Microsoft PowerPoint on PC & Mobile!) customized for all 9 user domains:
       - law (នីតិសាស្ត្រ)            : Friendly Scholar/Judge mascot + animated golden scales
       - economics (សេដ្ឋកិច្ច)       : Friendly Economist mascot + rising chart & spinning coin
       - accounting (គណនេយ្យ)        : Friendly Accountant mascot + balanced ledger & green tick
       - finance (ហិរញ្ញវត្ថុ)         : Friendly Financial Advisor mascot + growth shield & coins
       - management (គ្រប់គ្រង)       : Friendly Executive Leader mascot + rotating gears
       - marketing (ទីផ្សារ)          : Friendly Creative Marketer mascot + megaphone & target
       - data_analysis (វិភាគទិន្នន័យ) : Friendly Data Analyst mascot + scanning magnifier & bars
       - data_evaluation (វាយតម្លៃ)   : Friendly Quality Evaluator mascot + checklist & stars
       - audit_eval (វិភាគ-វាយតម្លៃ/សវនកម្ម): Friendly Audit Expert mascot + radar & verified seal
  2. Animated Topic Visuals (`រូបភាព Animation` — looping 24-frame `.gif` infographics):
       - Rotating interlocking gears (inspired by user's FSA Internal Audit Slide 4!)
       - Balancing golden scales of justice
       - Live animated bar/line economic & data dashboards
       - Sweeping quality evaluation meter (0% -> 96%)
       - 360-degree scanning audit compliance radar
       - Animated marketing bullseye & rising rocket
  3. Modernized Khmer Ornamental Motifs (`ក្បាច់ម៉ូតបែបខ្មែរកែច្នៃទំនើបកម្ម` — crisp transparent `.png`s):
       - Stylized Romduol / Lotus geometric corner filigree
       - Sleek Angkor diamond-lotus horizontal divider bar
       - Modernized Angkor prang + Phnom Penh executive cover silhouette
"""

from __future__ import annotations

import hashlib
import math
from pathlib import Path

from PIL import Image, ImageDraw

from ..config import BASE_DIR

ASSETS_CACHE_DIR = BASE_DIR / "generated_assets"
ASSETS_CACHE_DIR.mkdir(parents=True, exist_ok=True)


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
    digest = hashlib.md5(raw.encode("utf-8")).hexdigest()[:12]
    ext = "gif" if "gif" in prefix else "png"
    return ASSETS_CACHE_DIR / f"{prefix}_{digest}.{ext}"


def _draw_gear(
    draw: ImageDraw.ImageDraw,
    cx: float,
    cy: float,
    outer_r: float,
    inner_r: float,
    teeth: int,
    angle_deg: float,
    fill_rgba: tuple[int, int, int, int],
    hole_rgba: tuple[int, int, int, int],
) -> None:
    """Draw a crisp mechanical gear rotated to `angle_deg`."""
    pts: list[tuple[float, float]] = []
    step = 360.0 / teeth
    root_r = outer_r * 0.80
    for i in range(teeth):
        base = angle_deg + i * step
        for off, r in (
            (0.0, root_r),
            (step * 0.18, root_r),
            (step * 0.25, outer_r),
            (step * 0.55, outer_r),
            (step * 0.62, root_r),
        ):
            rad = math.radians(base + off)
            pts.append((cx + math.cos(rad) * r, cy + math.sin(rad) * r))
    draw.polygon(pts, fill=fill_rgba)
    draw.ellipse((cx - inner_r, cy - inner_r, cx + inner_r, cy + inner_r), fill=hole_rgba)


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

    # Pointed Cambodian kbach petal contour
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


def _save_animated_gif(frames_rgba: list[Image.Image], out_path: Path, duration_ms: int = 85) -> bytes:
    """Quantize RGBA frames cleanly onto a crisp solid/matte palette for universal PowerPoint GIF playback."""
    pal_frames: list[Image.Image] = []
    for fr in frames_rgba:
        rgb = fr.convert("RGB")
        pal = rgb.quantize(colors=240, method=Image.Quantize.MEDIANCUT)
        pal_frames.append(pal)
    pal_frames[0].save(
        str(out_path),
        save_all=True,
        append_images=pal_frames[1:],
        optimize=True,
        duration=duration_ms,
        loop=0,
    )
    return out_path.read_bytes()


# =============================================================================
# 1. ANIMATED CARTOON MASCOT (`តុក្កតា Animation`) PER DOMAIN
# =============================================================================
def get_domain_mascot_gif(
    domain: str,
    primary_rgb: tuple[int, int, int],
    secondary_rgb: tuple[int, int, int],
    accent_rgb: tuple[int, int, int],
    bg_rgb: tuple[int, int, int] = (248, 250, 252),
) -> bytes:
    """
    Generate (or return cached) friendly looping 20-frame animated cartoon mascot GIF
    tailored to the selected presentation domain (plays natively in MS PowerPoint!).
    """
    dom = domain if domain in (
        "law", "economics", "accounting", "finance", "management",
        "marketing", "data_analysis", "data_evaluation", "audit_eval",
        "education", "tech", "medical", "general",
    ) else "general"
    path = _cache_key("mascot_gif_v1", dom, primary_rgb, secondary_rgb, accent_rgb, bg_rgb)
    if path.exists():
        return path.read_bytes()

    size = 220
    scale = 2
    W = size * scale
    frames: list[Image.Image] = []
    num_frames = 16

    skin = (255, 224, 189)
    skin_shade = (240, 198, 158)
    hair = (24, 32, 50)
    white = (255, 255, 255)
    gold = (234, 179, 8)
    soft_circle = _blend(bg_rgb, primary_rgb, 0.10)
    ring_col = _blend(bg_rgb, secondary_rgb, 0.45)

    for f in range(num_frames):
        t = f / num_frames
        phase = t * 2.0 * math.pi
        bob = math.sin(phase) * 10.0  # Gentle vertical floating
        wave = math.sin(phase) * 18.0  # Friendly waving arm angle
        blink = f in (9, 10)

        im = Image.new("RGBA", (W, W), _rgba(bg_rgb, 255))
        d = ImageDraw.Draw(im)

        # Soft circular backdrop aura + pulsing ring
        pulse_r = 204 + math.sin(phase) * 8
        d.ellipse((W / 2 - pulse_r, W / 2 - pulse_r, W / 2 + pulse_r, W / 2 + pulse_r), fill=_rgba(soft_circle, 255))
        d.ellipse(
            (W / 2 - pulse_r, W / 2 - pulse_r, W / 2 + pulse_r, W / 2 + pulse_r),
            outline=_rgba(ring_col, 255),
            width=5,
        )

        # Subtle floating sparkles
        for sx, sy, s_off in ((86, 98, 0.0), (394, 104, 1.8), (382, 360, 3.4)):
            sr = 9 + 5 * math.sin(phase + s_off)
            _draw_star(d, sx, sy, sr, sr * 0.42, 4, f * 9, _rgba(secondary_rgb, 220))

        cx = W * 0.44
        cy = W * 0.56 + bob

        # Drop shadow under character
        sh_w = 104 - bob * 0.8
        d.ellipse((cx - sh_w, W * 0.85, cx + sh_w, W * 0.89), fill=_rgba(_blend(bg_rgb, (15, 23, 42), 0.14), 255))

        # Torso / Professional Suit or Khmer Executive Attire
        d.rounded_rectangle((cx - 72, cy + 16, cx + 72, cy + 128), radius=38, fill=_rgba(primary_rgb, 255))
        # Crisp white collar + accent tie/scarf
        d.polygon([(cx - 26, cy + 16), (cx + 26, cy + 16), (cx, cy + 62)], fill=_rgba(white, 255))
        d.polygon([(cx - 10, cy + 36), (cx + 10, cy + 36), (cx + 14, cy + 104), (cx, cy + 118), (cx - 14, cy + 104)], fill=_rgba(secondary_rgb, 255))

        # Left waving arm
        arm_end_x = cx - 98 + math.sin(phase) * 14
        arm_end_y = cy + 8 - math.cos(phase) * 18
        d.line([(cx - 64, cy + 44), (arm_end_x, arm_end_y)], fill=_rgba(primary_rgb, 255), width=26)
        d.ellipse((arm_end_x - 16, arm_end_y - 16, arm_end_x + 16, arm_end_y + 16), fill=_rgba(skin, 255))

        # Right arm holding domain prop
        d.line([(cx + 64, cy + 44), (cx + 116, cy + 54 + math.sin(phase) * 6)], fill=_rgba(primary_rgb, 255), width=26)
        d.ellipse((cx + 102, cy + 40 + math.sin(phase) * 6, cx + 132, cy + 70 + math.sin(phase) * 6), fill=_rgba(skin, 255))

        # Cute rounded head + ears
        d.ellipse((cx - 74, cy - 118, cx + 74, cy + 26), fill=_rgba(skin, 255))
        d.ellipse((cx - 86, cy - 58, cx - 60, cy - 26), fill=_rgba(skin_shade, 255))
        d.ellipse((cx + 60, cy - 58, cx + 86, cy - 26), fill=_rgba(skin_shade, 255))

        # Neat sleek hair
        d.pieslice((cx - 76, cy - 126, cx + 76, cy - 10), start=185, end=355, fill=_rgba(hair, 255))
        d.ellipse((cx - 72, cy - 122, cx + 40, cy - 72), fill=_rgba(hair, 255))

        # Domain-specific headwear accent (e.g. Graduation cap for education, subtle gold emblem for law/audit)
        if dom == "education":
            d.polygon([(cx, cy - 154), (cx + 82, cy - 124), (cx, cy - 98), (cx - 82, cy - 124)], fill=_rgba(primary_rgb, 255))
            d.line([(cx + 70, cy - 122), (cx + 76 + wave * 0.4, cy - 84)], fill=_rgba(gold, 255), width=6)
        elif dom in ("law", "audit_eval"):
            # Subtle modern scholar glasses
            d.ellipse((cx - 52, cy - 66, cx - 8, cy - 30), outline=_rgba(primary_rgb, 255), width=5)
            d.ellipse((cx + 8, cy - 66, cx + 52, cy - 30), outline=_rgba(primary_rgb, 255), width=5)
            d.line([(cx - 8, cy - 48), (cx + 8, cy - 48)], fill=_rgba(primary_rgb, 255), width=4)

        # Expressive eyes (blink smoothly!)
        if blink:
            d.line([(cx - 40, cy - 48), (cx - 18, cy - 48)], fill=_rgba(hair, 255), width=6)
            d.line([(cx + 18, cy - 48), (cx + 40, cy - 48)], fill=_rgba(hair, 255), width=6)
        else:
            d.ellipse((cx - 40, cy - 58, cx - 18, cy - 36), fill=_rgba(hair, 255))
            d.ellipse((cx + 18, cy - 58, cx + 40, cy - 36), fill=_rgba(hair, 255))
            d.ellipse((cx - 35, cy - 55, cx - 27, cy - 47), fill=_rgba(white, 255))
            d.ellipse((cx + 23, cy - 55, cx + 31, cy - 47), fill=_rgba(white, 255))

        # Rosy cheeks & warm friendly smile
        d.ellipse((cx - 58, cy - 32, cx - 36, cy - 18), fill=_rgba((251, 146, 156), 170))
        d.ellipse((cx + 36, cy - 32, cx + 58, cy - 18), fill=_rgba((251, 146, 156), 170))
        d.arc((cx - 24, cy - 34, cx + 24, cy - 2), start=20, end=160, fill=_rgba((180, 60, 70), 255), width=6)

        # Animated Domain Prop on the right side (px, py)
        px, py = W * 0.77, W * 0.44 + math.cos(phase) * 7
        if dom == "law":
            # Balancing Golden Scales of Justice
            tilt = math.sin(phase) * 14
            d.line([(px, py - 58), (px, py + 44)], fill=_rgba(gold, 255), width=8)
            d.rectangle((px - 28, py + 38, px + 28, py + 50), fill=_rgba(gold, 255))
            d.line([(px - 54, py - 42 + tilt), (px + 54, py - 42 - tilt)], fill=_rgba(gold, 255), width=7)
            for sx, sy_off in ((px - 50, tilt), (px + 50, -tilt)):
                d.line([(sx, py - 42 + sy_off), (sx - 18, py - 6 + sy_off)], fill=_rgba(primary_rgb, 255), width=3)
                d.line([(sx, py - 42 + sy_off), (sx + 18, py - 6 + sy_off)], fill=_rgba(primary_rgb, 255), width=3)
                d.pieslice((sx - 22, py - 20 + sy_off, sx + 22, py + 12 + sy_off), 0, 180, fill=_rgba(secondary_rgb, 255))
        elif dom in ("economics", "finance"):
            # Rising Economic Bar Chart + Golden Coin
            for bi, bh in enumerate((34, 52, 74)):
                anim_h = bh + math.sin(phase + bi * 0.9) * 12
                bx = px - 46 + bi * 32
                d.rounded_rectangle((bx, py + 42 - anim_h, bx + 22, py + 42), radius=5, fill=_rgba(accent_rgb if bi == 2 else primary_rgb, 255))
            coin_w = max(8, abs(math.cos(phase)) * 28)
            d.ellipse((px - coin_w, py - 74, px + coin_w, py - 24), fill=_rgba(gold, 255), outline=_rgba(secondary_rgb, 255), width=4)
        elif dom in ("accounting", "data_evaluation"):
            # Animated Ledger / Evaluation Clipboard with Ticking Green Check
            d.rounded_rectangle((px - 42, py - 58, px + 42, py + 46), radius=12, fill=_rgba(white, 255), outline=_rgba(primary_rgb, 255), width=5)
            d.rounded_rectangle((px - 22, py - 68, px + 22, py - 48), radius=6, fill=_rgba(secondary_rgb, 255))
            for li in range(3):
                ly = py - 30 + li * 24
                d.line([(px - 26, ly), (px + 24, ly)], fill=_rgba(_blend(primary_rgb, white, 0.5), 255), width=6)
            chk_r = 24 + math.sin(phase) * 3
            d.ellipse((px + 12 - chk_r, py + 24 - chk_r, px + 12 + chk_r, py + 24 + chk_r), fill=_rgba((16, 185, 129), 255))
            d.line([(px, py + 24), (px + 9, py + 34), (px + 26, py + 13)], fill=_rgba(white, 255), width=6)
        elif dom == "management":
            # Interlocking Rotating Gears!
            _draw_gear(d, px - 14, py - 18, 36, 14, 8, f * 18, _rgba(accent_rgb, 255), _rgba(bg_rgb, 255))
            _draw_gear(d, px + 26, py + 24, 28, 10, 8, -f * 18 + 22, _rgba(secondary_rgb, 255), _rgba(bg_rgb, 255))
        elif dom == "marketing":
            # Pulsing Bullseye Target + Arrow
            for ri, col in ((46, secondary_rgb), (32, white), (18, accent_rgb)):
                r_p = ri + math.sin(phase) * 3
                d.ellipse((px - r_p, py - r_p, px + r_p, py + r_p), fill=_rgba(col, 255))
            arr_off = math.sin(phase) * 6
            d.line([(px + 42 + arr_off, py - 42 - arr_off), (px + 4, py - 4)], fill=_rgba(primary_rgb, 255), width=7)
        elif dom in ("data_analysis", "audit_eval", "tech"):
            # Scanning Radar / Magnifying Glass over Live Data Bars
            for bi, bh in enumerate((28, 52, 40, 64)):
                anim_h = bh + math.sin(phase + bi * 1.1) * 10
                bx = px - 46 + bi * 22
                d.rounded_rectangle((bx, py + 44 - anim_h, bx + 15, py + 44), radius=4, fill=_rgba(primary_rgb if bi % 2 == 0 else accent_rgb, 255))
            gx = px + math.cos(phase) * 14
            gy = py - 24 + math.sin(phase) * 10
            d.ellipse((gx - 28, gy - 28, gx + 28, gy + 28), fill=_rgba(_blend(white, accent_rgb, 0.25), 180), outline=_rgba(secondary_rgb, 255), width=6)
            d.line([(gx + 20, gy + 20), (gx + 44, gy + 44)], fill=_rgba(primary_rgb, 255), width=8)
        else:
            # Glowing Innovation Lightbulb / Star Badge
            glow = 34 + math.sin(phase) * 5
            d.ellipse((px - glow, py - glow, px + glow, py + glow), fill=_rgba(secondary_rgb, 255))
            _draw_star(d, px, py, 20, 9, 5, f * 9, _rgba(white, 255))

        frames.append(im.resize((size, size), Image.Resampling.LANCZOS))

    return _save_animated_gif(frames, path, duration_ms=90)


# =============================================================================
# 2. ANIMATED TOPIC VISUAL ILLUSTRATION (`រូបភាព Animation`) PER DOMAIN
# =============================================================================
def get_domain_topic_visual_gif(
    domain: str,
    primary_rgb: tuple[int, int, int],
    secondary_rgb: tuple[int, int, int],
    accent_rgb: tuple[int, int, int],
    surface_rgb: tuple[int, int, int] = (255, 255, 255),
    variant: int = 0,
) -> bytes:
    """
    Generate a smooth 20-frame animated domain infographic GIF (400x290) suitable for
    visual_explain & executive highlight slides.
    Supports `variant` (0..3) so multiple slides in one deck show genuinely DIFFERENT animations!
    """
    base_dom = domain or "general"
    alt_pool = [d for d in ("management", "data_analysis", "data_evaluation", "economics", "audit_eval", "general") if d != base_dom]
    dom = base_dom if variant == 0 else alt_pool[(variant - 1) % len(alt_pool)]
    path = _cache_key("visual_gif_v1", dom, primary_rgb, secondary_rgb, accent_rgb, surface_rgb)
    if path.exists():
        return path.read_bytes()

    out_w, out_h = 400, 290
    scale = 2
    W, H = out_w * scale, out_h * scale
    frames: list[Image.Image] = []
    num_frames = 20
    white = (255, 255, 255)
    gold = (234, 179, 8)
    grid_col = _blend(surface_rgb, primary_rgb, 0.12)

    for f in range(num_frames):
        t = f / num_frames
        phase = t * 2.0 * math.pi
        im = Image.new("RGBA", (W, H), _rgba(surface_rgb, 255))
        d = ImageDraw.Draw(im)

        # Subtle decorative backdrop grid / soft rings
        d.ellipse((W * 0.12, H * 0.06, W * 0.88, H * 0.94), fill=_rgba(_blend(surface_rgb, primary_rgb, 0.04), 255))

        if dom == "management":
            # 3 Interlocking Rotating Gears (Directly inspired by user's Slide 4!)
            _draw_gear(d, W * 0.36, H * 0.42, 138, 66, 9, f * 15, _rgba(accent_rgb, 255), _rgba(surface_rgb, 255))
            _draw_gear(d, W * 0.68, H * 0.43, 126, 58, 9, -f * 15 + 20, _rgba(primary_rgb, 255), _rgba(surface_rgb, 255))
            _draw_gear(d, W * 0.52, H * 0.73, 114, 52, 9, f * 15 + 10, _rgba(secondary_rgb, 255), _rgba(surface_rgb, 255))

        elif dom == "law":
            # Animated Golden Scales of Justice + Constitution Book & Seal
            tilt = math.sin(phase) * 28
            cx, cy = W * 0.50, H * 0.52
            # Pillar & base
            d.rounded_rectangle((cx - 110, cy + 160, cx + 110, cy + 195), radius=14, fill=_rgba(primary_rgb, 255))
            d.rounded_rectangle((cx - 72, cy + 132, cx + 72, cy + 164), radius=10, fill=_rgba(secondary_rgb, 255))
            d.rectangle((cx - 14, cy - 165, cx + 14, cy + 135), fill=_rgba(gold, 255))
            d.ellipse((cx - 28, cy - 190, cx + 28, cy - 134), fill=_rgba(gold, 255))
            # Beam
            lx, ly = cx - 210, cy - 125 + tilt
            rx, ry = cx + 210, cy - 125 - tilt
            d.line([(lx, ly), (rx, ry)], fill=_rgba(gold, 255), width=16)
            for px, py in ((lx + 24, ly), (rx - 24, ry)):
                d.line([(px, py), (px - 58, py + 145)], fill=_rgba(primary_rgb, 255), width=6)
                d.line([(px, py), (px + 58, py + 145)], fill=_rgba(primary_rgb, 255), width=6)
                d.pieslice((px - 74, py + 105, px + 74, py + 195), 0, 180, fill=_rgba(accent_rgb, 255), outline=_rgba(gold, 255), width=5)

        elif dom in ("economics", "finance"):
            # Animated Rising Financial / Economic Bars + Sweeping Growth Curve + Pulse Dot
            base_y = H * 0.80
            for gy in range(4):
                yy = H * 0.22 + gy * (H * 0.19)
                d.line([(W * 0.10, yy), (W * 0.90, yy)], fill=_rgba(grid_col, 255), width=3)
            bar_vals = [0.32, 0.48, 0.42, 0.66, 0.78, 0.92]
            curve_pts = []
            for i, val in enumerate(bar_vals):
                bx = W * 0.14 + i * (W * 0.125)
                pulse = 1.0 + 0.08 * math.sin(phase - i * 0.7)
                bh = H * 0.56 * val * pulse
                col = secondary_rgb if i == len(bar_vals) - 1 else (accent_rgb if i % 2 else primary_rgb)
                d.rounded_rectangle((bx, base_y - bh, bx + 68, base_y), radius=12, fill=_rgba(col, 255))
                curve_pts.append((bx + 34, base_y - bh - 26))
            d.line(curve_pts, fill=_rgba(gold, 255), width=10)
            for idx_p, (px, py) in enumerate(curve_pts):
                r = 14 + (6 if idx_p == int(t * len(curve_pts)) % len(curve_pts) else 0)
                d.ellipse((px - r, py - r, px + r, py + r), fill=_rgba(white, 255), outline=_rgba(secondary_rgb, 255), width=6)

        elif dom == "accounting":
            # Animated Balance Sheet Ledger with Balancing Left/Right Equilibrium Gauges
            d.rounded_rectangle((W * 0.10, H * 0.12, W * 0.90, H * 0.88), radius=24, fill=_rgba(white, 255), outline=_rgba(primary_rgb, 255), width=6)
            d.rounded_rectangle((W * 0.10, H * 0.12, W * 0.90, H * 0.28), radius=20, fill=_rgba(primary_rgb, 255))
            d.line([(W * 0.50, H * 0.28), (W * 0.50, H * 0.84)], fill=_rgba(grid_col, 255), width=5)
            for row in range(4):
                ry = H * 0.35 + row * 72
                w1 = 150 + 55 * math.sin(phase + row * 0.8)
                w2 = 150 + 55 * math.sin(phase + row * 0.8)
                d.rounded_rectangle((W * 0.15, ry, W * 0.15 + w1, ry + 34), radius=10, fill=_rgba(accent_rgb, 235))
                d.rounded_rectangle((W * 0.55, ry, W * 0.55 + w2, ry + 34), radius=10, fill=_rgba(secondary_rgb, 235))
            # Green verified balance badge
            br = 46 + math.sin(phase) * 5
            d.ellipse((W * 0.84 - br, H * 0.82 - br, W * 0.84 + br, H * 0.82 + br), fill=_rgba((16, 185, 129), 255))
            d.line([(W * 0.81, H * 0.82), (W * 0.835, H * 0.855), (W * 0.88, H * 0.78)], fill=_rgba(white, 255), width=10)

        elif dom == "marketing":
            # Pulsing Bullseye Target + Orbiting Audience Nodes + Rising Rocket Arrow
            cx, cy = W * 0.44, H * 0.52
            for r_base, col in ((195, _blend(surface_rgb, primary_rgb, 0.15)), (145, secondary_rgb), (95, white), (48, accent_rgb)):
                rr = r_base + math.sin(phase) * 7
                d.ellipse((cx - rr, cy - rr, cx + rr, cy + rr), fill=_rgba(col, 255))
            # Orbiting campaign nodes
            for oi in range(3):
                ang = phase + oi * (2 * math.pi / 3)
                ox = cx + math.cos(ang) * 215
                oy = cy + math.sin(ang) * 165
                d.ellipse((ox - 24, oy - 24, ox + 24, oy + 24), fill=_rgba(primary_rgb, 255), outline=_rgba(white, 255), width=5)
            # Rising campaign arrow on right
            arr_y = H * 0.55 - math.sin(phase) * 28
            d.polygon(
                [(W * 0.80, arr_y - 95), (W * 0.87, arr_y - 15), (W * 0.83, arr_y - 15), (W * 0.83, arr_y + 95), (W * 0.77, arr_y + 95), (W * 0.77, arr_y - 15), (W * 0.73, arr_y - 15)],
                fill=_rgba(secondary_rgb, 255),
            )

        elif dom in ("data_analysis", "tech"):
            # Animated Live Data Analytics Dashboard (Pie + Live Bars + Trend Wave)
            d.rounded_rectangle((W * 0.06, H * 0.08, W * 0.94, H * 0.92), radius=26, fill=_rgba(white, 255), outline=_rgba(grid_col, 255), width=5)
            # Left Donut Chart animating sweep
            sweep = 220 + int(math.sin(phase) * 45)
            d.pieslice((W * 0.12, H * 0.22, W * 0.44, H * 0.74), start=-90, end=-90 + sweep, fill=_rgba(primary_rgb, 255))
            d.pieslice((W * 0.12, H * 0.22, W * 0.44, H * 0.74), start=-90 + sweep, end=270, fill=_rgba(secondary_rgb, 255))
            d.ellipse((W * 0.19, H * 0.33, W * 0.37, H * 0.63), fill=_rgba(white, 255))
            # Right animated bar chart
            for bi in range(5):
                bh = 90 + 85 * (0.5 + 0.5 * math.sin(phase + bi * 0.85))
                bx = W * 0.52 + bi * 64
                col = accent_rgb if bi % 2 else primary_rgb
                d.rounded_rectangle((bx, H * 0.78 - bh, bx + 44, H * 0.78), radius=9, fill=_rgba(col, 255))
            # Scanning line across bars
            scan_x = W * 0.52 + t * (W * 0.36)
            d.line([(scan_x, H * 0.18), (scan_x, H * 0.82)], fill=_rgba(secondary_rgb, 180), width=5)

        elif dom == "data_evaluation":
            # Sweeping Quality Evaluation Gauge + 5 Pulsing Evaluation Stars
            cx, cy = W * 0.50, H * 0.62
            r_out = 210
            d.arc((cx - r_out, cy - r_out, cx + r_out, cy + r_out), start=180, end=360, fill=_rgba(grid_col, 255), width=42)
            val_sweep = 180 + int(135 + math.sin(phase) * 28)
            d.arc((cx - r_out, cy - r_out, cx + r_out, cy + r_out), start=180, end=val_sweep, fill=_rgba(accent_rgb, 255), width=42)
            # Needle
            ang = math.radians(val_sweep)
            nx = cx + math.cos(ang) * 160
            ny = cy + math.sin(ang) * 160
            d.line([(cx, cy), (nx, ny)], fill=_rgba(primary_rgb, 255), width=14)
            d.ellipse((cx - 24, cy - 24, cx + 24, cy + 24), fill=_rgba(secondary_rgb, 255))
            # 5 stars along bottom
            for si in range(5):
                sx = W * 0.22 + si * (W * 0.14)
                sr = 26 + (5 if si == int(t * 5) else 0)
                _draw_star(d, sx, H * 0.84, sr, sr * 0.45, 5, 0, _rgba(gold, 255))

        elif dom == "audit_eval":
            # 360-Degree Audit & Data Evaluation Radar Scanner + Verified Check Nodes
            cx, cy = W * 0.50, H * 0.50
            for rr in (225, 165, 105, 45):
                d.ellipse((cx - rr, cy - rr, cx + rr, cy + rr), outline=_rgba(_blend(surface_rgb, primary_rgb, 0.28), 255), width=4)
            d.line([(cx - 235, cy), (cx + 235, cy)], fill=_rgba(grid_col, 255), width=3)
            d.line([(cx, cy - 235), (cx, cy + 235)], fill=_rgba(grid_col, 255), width=3)
            # Sweeping radar sector
            sweep_deg = f * 15
            d.pieslice((cx - 225, cy - 225, cx + 225, cy + 225), start=sweep_deg - 42, end=sweep_deg, fill=_rgba(accent_rgb, 95))
            rad = math.radians(sweep_deg)
            d.line([(cx, cy), (cx + math.cos(rad) * 225, cy + math.sin(rad) * 225)], fill=_rgba(accent_rgb, 255), width=8)
            # 4 audited verified nodes pulsing
            for ni, (nx, ny) in enumerate(((cx - 120, cy - 90), (cx + 135, cy - 70), (cx + 95, cy + 110), (cx - 110, cy + 100))):
                pr = 26 + math.sin(phase + ni * 1.4) * 5
                d.ellipse((nx - pr, ny - pr, nx + pr, ny + pr), fill=_rgba((16, 185, 129), 255), outline=_rgba(white, 255), width=5)
                d.line([(nx - 10, ny), (nx - 2, ny + 9), (nx + 12, ny - 8)], fill=_rgba(white, 255), width=6)
            d.ellipse((cx - 32, cy - 32, cx + 32, cy + 32), fill=_rgba(primary_rgb, 255), outline=_rgba(gold, 255), width=6)

        else:
            # Modern Connected Knowledge Hub Orbiting Nodes (Education / General / Medical)
            cx, cy = W * 0.50, H * 0.50
            d.ellipse((cx - 175, cy - 175, cx + 175, cy + 175), outline=_rgba(grid_col, 255), width=5)
            for oi in range(5):
                ang = phase + oi * (2 * math.pi / 5)
                ox = cx + math.cos(ang) * 175
                oy = cy + math.sin(ang) * 155
                d.line([(cx, cy), (ox, oy)], fill=_rgba(_blend(surface_rgb, secondary_rgb, 0.45), 255), width=5)
                col = secondary_rgb if oi % 2 else accent_rgb
                d.ellipse((ox - 34, oy - 34, ox + 34, oy + 34), fill=_rgba(col, 255), outline=_rgba(white, 255), width=5)
            hub_r = 74 + math.sin(phase) * 6
            d.ellipse((cx - hub_r, cy - hub_r, cx + hub_r, cy + hub_r), fill=_rgba(primary_rgb, 255), outline=_rgba(gold, 255), width=7)
            _draw_star(d, cx, cy, 34, 15, 6, f * 7.5, _rgba(white, 255))

        frames.append(im.resize((out_w, out_h), Image.Resampling.LANCZOS))

    return _save_animated_gif(frames, path, duration_ms=80)


# =============================================================================
# 3. MODERNIZED KHMER ORNAMENTAL MOTIFS (`ក្បាច់ម៉ូតបែបខ្មែរកែច្នៃទំនើបកម្ម`)
# =============================================================================
def get_khmer_corner_motif_png(
    primary_rgb: tuple[int, int, int],
    gold_rgb: tuple[int, int, int] = (202, 138, 4),
    corner: str = "bottom_right",
) -> bytes:
    """
    Generate a sleek, contemporary geometric Khmer Romduol / Lotus corner ornament
    (transparent PNG, 2x supersampled) that elevates slides without visual clutter.
    """
    path = _cache_key("khmer_corner_png_v1", primary_rgb, gold_rgb, corner)
    if path.exists():
        return path.read_bytes()

    size = 240
    S = size * 2
    im = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)

    # Anchor near bottom-right of canvas, then flip as needed
    ax, ay = S - 28, S - 28

    # Modernized concentric Angkor arcs
    for r, col, w in (
        (330, _rgba(gold_rgb, 70), 4),
        (275, _rgba(primary_rgb, 55), 5),
        (210, _rgba(gold_rgb, 110), 4),
    ):
        d.arc((ax - r, ay - r, ax + r, ay + r), start=180, end=270, fill=col, width=w)

    # Stylized Cambodian Lotus / Kbach Romduol fan radiating into the corner
    for ang_deg, length, width, col in (
        (225, 225, 58, _rgba(gold_rgb, 155)),
        (205, 195, 44, _rgba(primary_rgb, 125)),
        (245, 195, 44, _rgba(primary_rgb, 125)),
        (190, 150, 32, _rgba(gold_rgb, 130)),
        (260, 150, 32, _rgba(gold_rgb, 130)),
        (225, 140, 34, _rgba(primary_rgb, 165)),
    ):
        _draw_khmer_lotus_petal(d, ax, ay, length, width, ang_deg, col, outline_rgba=_rgba(gold_rgb, 190))

    # Crisp geometric Khmer diamond jewel accents along the outer arc
    for ang_deg in (195, 210, 225, 240, 255):
        rad = math.radians(ang_deg)
        jx = ax + math.cos(rad) * 275
        jy = ay + math.sin(rad) * 275
        _draw_star(d, jx, jy, 15, 7, 4, ang_deg, _rgba(gold_rgb, 195))

    # Center lotus bud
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

    cy = H // 2
    cx = W // 2
    # Tapered metallic gold side lines
    d.line([(40, cy), (cx - 110, cy)], fill=_rgba(gold_rgb, 210), width=5)
    d.line([(cx + 110, cy), (W - 40, cy)], fill=_rgba(gold_rgb, 210), width=5)
    d.line([(120, cy - 8), (cx - 135, cy - 8)], fill=_rgba(primary_rgb, 110), width=2)
    d.line([(cx + 135, cy - 8), (W - 120, cy - 8)], fill=_rgba(primary_rgb, 110), width=2)

    # Central modernized Khmer Romduol motif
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
    """
    Generate a subtle, dignified modernized Cambodian skyline + stylized Angkor lotus spire
    silhouette for cover slides (directly inspired by Page 1 of the user's official deck!).
    """
    path = _cache_key("angkor_skyline_png_v1", primary_rgb, accent_rgb)
    if path.exists():
        return path.read_bytes()

    w, h = 1280, 220
    im = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)

    sil_col = _rgba(_blend(primary_rgb, (0, 0, 0), 0.25), 78)
    spire_col = _rgba(accent_rgb, 62)

    # Modern Phnom Penh architectural towers (left & right wings)
    buildings = [
        (20, 125, 78), (88, 92, 134), (142, 130, 198), (208, 72, 264),
        (274, 112, 338), (348, 86, 405), (860, 95, 922), (932, 64, 988),
        (998, 108, 1060), (1070, 82, 1125), (1135, 122, 1196), (1205, 98, 1265),
    ]
    for x0, top_y, x1 in buildings:
        d.rectangle((x0, top_y, x1, h), fill=sil_col)
        # Sleek antenna / crown
        mx = (x0 + x1) // 2
        if top_y < 100:
            d.rectangle((mx - 2, top_y - 26, mx + 2, top_y), fill=sil_col)

    # Stylized Modern Angkor 3-Tower Silhouette in center (subtle & elegant)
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
# 4. 520+ CURATED ANIMATED VISUAL CATALOG (CHARACTERS, ANIMALS, OBJECTS, LEGAL)
# =============================================================================
def _build_visual_asset_catalog() -> dict[str, dict]:
    """
    Build 520+ distinct animated visual presets across 10 categories:
    kids (boy/girl), 12+ wildlife species, adults (men/women), students (boy/girl),
    office workers (men/women), lawyers & judges (men/women), legal objects,
    work/study tools, business/data objects, and modernized Khmer animated motifs.
    Metadata lives in a tiny dict (~200KB); GIFs render lazily and cache on disk.
    """
    catalog: dict[str, dict] = {}

    def _add(cat: str, archetype: str, variant_key: str, label_km: str, label_en: str, domains: tuple[str, ...], prop: str, hair_style: str = "neat", badge: str = ""):
        idx = sum(1 for v in catalog.values() if v["category"] == cat) + 1
        aid = f"{cat}_{variant_key}_{idx:03d}"
        catalog[aid] = {
            "id": aid,
            "category": cat,
            "archetype": archetype,
            "variant": variant_key,
            "label_km": label_km,
            "label_en": label_en,
            "domains": domains,
            "prop": prop,
            "hair_style": hair_style,
            "badge": badge,
        }

    # 1. Kids Boy & Girl (52)
    kid_actions = [
        ("reading", "កំពុងអានសៀវភៅ", "Reading"), ("raising_hand", "លើកដៃឆ្លើយ", "Raising Hand"),
        ("counting", "រាប់លេខ", "Counting"), ("painting", "គូររូបច្នៃប្រឌិត", "Painting"),
        ("globe", "ស្វែងយល់ពិភពលោក", "World Study"), ("rocket", "ស្រមៃអវកាស", "Dream Rocket"),
        ("backpack", "ទៅសាលារៀន", "School Bag"), ("magnifier", "ស្វែងរកចំណេះដឹង", "Explorer"),
        ("music", "តន្ត្រីសប្បាយ", "Music"), ("trophy", "កុមារឆ្នើម", "Star Kid"),
        ("tablet", "រៀនឌីជីថល", "Smart Tablet"), ("planting", "ស្រឡាញ់បរិស្ថាន", "Eco Kid"),
        ("puzzle", "ដោះស្រាយល្បែងប្រាជ្ញា", "Puzzle"),
    ]
    for g_key, g_km, g_en in (("boy", "ក្មេងប្រុស", "Boy"), ("girl", "ក្មេងស្រី", "Girl")):
        for act_idx, (act, a_km, a_en) in enumerate(kid_actions):
            _add("kids", "character", f"kid_{g_key}_{act}", f"{g_km} {a_km}", f"Kid {g_en} - {a_en}", ("education", "general"), act, hair_style=g_key, badge="kid")
            _add("kids", "character", f"kid_{g_key}_{act}_joy", f"{g_km} រីករាយ {a_km}", f"Happy Kid {g_en} - {a_en}", ("education", "general"), act, hair_style=g_key, badge="star")

    # 2. Animals All Species (52)
    species = [
        ("owl", "សត្វទីទុយបណ្ឌិត", "Wise Owl", ("education", "law", "general")),
        ("lion", "តោក្លាហាន", "Brave Lion", ("management", "law", "finance")),
        ("elephant", "ដំរីកម្ពុជា", "Royal Elephant", ("general", "law", "management")),
        ("rabbit", "ទន្សាយរហ័សរហួន", "Swift Rabbit", ("education", "marketing", "tech")),
        ("fox", "កញ្ជ្រោងឆ្លាតវៃ", "Smart Fox", ("marketing", "economics", "tech")),
        ("panda", "ខ្លាឃ្មុំផេនដា", "Friendly Panda", ("education", "general")),
        ("eagle", "ឥន្ទ្រីទស្សនវិស័យ", "Vision Eagle", ("management", "audit_eval", "finance")),
        ("dolphin", "ផ្សោតមេគង្គ", "Mekong Dolphin", ("general", "economics", "education")),
        ("butterfly", "មេអំបៅរស់រវើក", "Vibrant Butterfly", ("education", "marketing", "general")),
        ("turtle", "អណ្តើកអត់ធ្មត់", "Steady Turtle", ("finance", "accounting", "education")),
        ("bee", "ឃ្មុំឧស្សាហ៍ព្យាយាម", "Busy Bee", ("management", "data_analysis", "economics")),
        ("deer", "រមាំងប្រយ័ត្នប្រយែង", "Alert Deer", ("audit_eval", "law", "general")),
        ("cat", "ឆ្មាគួរឱ្យស្រឡាញ់", "Clever Cat", ("education", "tech", "general")),
    ]
    animal_moods = [
        ("classic", "ធម្មជាតិ", "Classic", "sparkle"),
        ("scholar", "ពាក់វ៉ែនតា", "Scholar", "glasses"),
        ("leader", "ដឹកនាំ", "Leader", "crown"),
        ("data", "វិភាគ", "Analyst", "chart"),
    ]
    for sp, sp_km, sp_en, doms in species:
        for mk, m_km, m_en, prop in animal_moods:
            _add("animals", "animal", f"{sp}_{mk}", f"{sp_km} ({m_km})", f"{sp_en} - {m_en}", doms, f"{sp}:{prop}", badge=sp)

    # 3. Adults Men & Women (52)
    adult_roles = [
        ("speaker", "វាគ្មិនបទបង្ហាញ", "Keynote Speaker", ("general", "management")),
        ("mentor", "គ្រូបង្គោល", "Mentor", ("education", "management")),
        ("leader", "ថ្នាក់ដឹកនាំ", "Executive", ("management", "finance")),
        ("diplomat", "អ្នកការទូត", "Diplomat", ("law", "general")),
        ("researcher", "អ្នកស្រាវជ្រាវ", "Researcher", ("data_analysis", "education")),
        ("advisor", "ទីប្រឹក្សាជាន់ខ្ពស់", "Senior Advisor", ("audit_eval", "economics")),
        ("entrepreneur", "សហគ្រិន", "Entrepreneur", ("marketing", "economics")),
        ("planner", "អ្នករៀបចំយុទ្ធសាស្ត្រ", "Strategist", ("management", "economics")),
        ("citizen", "អ្នកប្រើប្រាស់ទូទៅ", "Citizen", ("general", "law")),
        ("doctor", "គ្រូពេទ្យជំនាញ", "Physician", ("medical", "general")),
        ("engineer", "វិស្វករ", "Engineer", ("tech", "data_analysis")),
        ("trainer", "គ្រូបណ្តុះបណ្តាល", "Corporate Trainer", ("education", "management")),
        ("author", "អ្នកនិពន្ធឯកសារ", "Author", ("education", "law")),
    ]
    for g_key, g_km, g_en in (("man", "បុរស", "Man"), ("woman", "ស្ត្រី", "Woman")):
        for rk, r_km, r_en, doms in adult_roles:
            _add("adults", "character", f"adult_{g_key}_{rk}", f"{g_km}{r_km}", f"Adult {g_en} - {r_en}", doms, rk, hair_style=f"adult_{g_key}", badge="suit")
            _add("adults", "character", f"adult_{g_key}_{rk}_wave", f"{g_km}{r_km} ស្វាគមន៍", f"Greeting {g_en} - {r_en}", doms, rk, hair_style=f"adult_{g_key}", badge="wave")

    # 4. Students Boy & Girl (52)
    student_styles = [
        ("uni_books", "កាន់សៀវភៅសិក្សា", "University Books"),
        ("laptop", "ប្រើកុំព្យូទ័រស្រាវជ្រាវ", "Research Laptop"),
        ("grad_cap", "មួកបញ្ចប់ការសិក្សា", "Graduating Scholar"),
        ("debate", "ឡើងធ្វើបទបង្ហាញ", "Student Presenter"),
        ("science", "ពិសោធន៍វិទ្យាសាស្ត្រ", "Lab Researcher"),
        ("law_student", "និស្សិតនីតិសាស្ត្រ", "Law Student"),
        ("econ_student", "និស្សិតសេដ្ឋកិច្ច", "Economics Student"),
        ("acct_student", "និស្សិតគណនេយ្យ", "Accounting Student"),
        ("data_student", "និស្សិតទិន្នន័យ", "Data Student"),
        ("library", "អានក្នុងបណ្ណាល័យ", "Library Study"),
        ("exam_star", "ប្រឡងជាប់និទ្ទេស A", "Top Scorer"),
        ("note_taking", "កត់ត្រាមេរៀន", "Note Taking"),
        ("teamwork", "សិក្សាជាក្រុម", "Study Group"),
    ]
    for g_key, g_km, g_en in (("boy", "និស្សិតប្រុស", "Male Student"), ("girl", "និស្សិតស្រី", "Female Student")):
        for sk, s_km, s_en in student_styles:
            _add("students", "character", f"student_{g_key}_{sk}", f"{g_km} {s_km}", f"{g_en} - {s_en}", ("education", "law", "economics"), sk, hair_style=f"student_{g_key}", badge="grad")
            _add("students", "character", f"student_{g_key}_{sk}_honors", f"{g_km} កិត្តិយស {s_km}", f"Honors {g_en} - {s_en}", ("education", "law"), sk, hair_style=f"student_{g_key}", badge="trophy")

    # 5. Office Workers Men & Women (52)
    worker_roles = [
        ("auditor", "សវនករផ្ទៃក្នុង", "Internal Auditor", ("audit_eval", "accounting")),
        ("accountant", "គណនេយ្យករ", "Accountant", ("accounting", "finance")),
        ("analyst", "អ្នកវិភាគទិន្នន័យ", "Data Analyst", ("data_analysis", "data_evaluation")),
        ("banker", "បុគ្គលិកធនាគារ", "Banking Officer", ("finance", "economics")),
        ("marketer", "អ្នកទីផ្សារ", "Marketing Specialist", ("marketing", "management")),
        ("hr_officer", "មន្ត្រីធនធានមនុស្ស", "HR Officer", ("management",)),
        ("project_mgr", "ប្រធានគម្រោង", "Project Manager", ("management", "data_evaluation")),
        ("compliance", "មន្ត្រីអនុលោមភាព", "Compliance Officer", ("audit_eval", "law")),
        ("civil_servant", "មន្ត្រីរាជការសាធារណៈ", "Civil Servant", ("law", "management")),
        ("it_spec", "អ្នកជំនាញ IT", "IT Specialist", ("tech", "data_analysis")),
        ("economist", "សេដ្ឋវិទូ", "Economist", ("economics", "finance")),
        ("evaluator", "អ្នកវាយតម្លៃគុណភាព", "Quality Evaluator", ("data_evaluation", "audit_eval")),
        ("secretary", "លេខាធិការដ្ឋាន", "Executive Coordinator", ("management", "general")),
    ]
    for g_key, g_km, g_en in (("man", "បុគ្គលិកប្រុស", "Male Staff"), ("woman", "បុគ្គលិកស្រី", "Female Staff")):
        for wk, w_km, w_en, doms in worker_roles:
            _add("workers", "character", f"worker_{g_key}_{wk}", f"{g_km} ({w_km})", f"{g_en} - {w_en}", doms, wk, hair_style=f"adult_{g_key}", badge="tie")
            _add("workers", "character", f"worker_{g_key}_{wk}_pro", f"{g_km} ជំនាញ {w_km}", f"Pro {g_en} - {w_en}", doms, wk, hair_style=f"adult_{g_key}", badge="check")

    # 6. Lawyers & Judges Men & Women (52)
    legal_roles = [
        ("advocate", "មេធាវីការពារក្តី", "Defense Advocate"),
        ("corporate_counsel", "ទីប្រឹក្សាច្បាប់ក្រុមហ៊ុន", "Corporate Counsel"),
        ("judge_supreme", "ចៅក្រមតុលាការកំពូល", "Supreme Judge"),
        ("judge_appeal", "ចៅក្រមសាលាឧទ្ធរណ៍", "Appellate Judge"),
        ("prosecutor", "ព្រះរាជអាជ្ញា", "Public Prosecutor"),
        ("constitutional", "អ្នកច្បាប់រដ្ឋធម្មនុញ្ញ", "Constitutional Jurist"),
        ("commercial_law", "អ្នកច្បាប់ពាណិជ្ជកម្ម", "Commercial Lawyer"),
        ("labor_law", "អាជ្ញាកណ្តាលការងារ", "Labor Arbitrator"),
        ("tax_law", "អ្នកច្បាប់ពន្ធដារ", "Tax & Fiscal Counsel"),
        ("notary", "សារការីផ្លូវការ", "Public Notary"),
        ("legal_auditor", "អធិការកិច្ចគតិយុត្ត", "Legal Inspector"),
        ("intl_law", "អ្នកច្បាប់អន្តរជាតិ", "International Jurist"),
        ("court_clerk", "ក្រឡាបញ្ជីតុលាការ", "Court Registrar"),
    ]
    for g_key, g_km, g_en in (("man", "ប្រុស", "Male"), ("woman", "ស្រី", "Female")):
        for lk, l_km, l_en in legal_roles:
            _add("lawyers", "character", f"legal_{g_key}_{lk}", f"{l_km} ({g_km})", f"{l_en} ({g_en})", ("law", "audit_eval"), f"legal_{lk}", hair_style=f"adult_{g_key}", badge="robe")
            _add("lawyers", "character", f"legal_{g_key}_{lk}_gavel", f"{l_km} យុត្តិធម៌ ({g_km})", f"{l_en} Justice ({g_en})", ("law", "audit_eval"), "scales", hair_style=f"adult_{g_key}", badge="gavel")

    # 7. Legal Objects (`វត្ថុច្បាប់`) (52)
    legal_items = [
        ("scales_gold", "ជញ្ជីងយុត្តិធម៌មាស", "Golden Scales of Justice"),
        ("gavel_strike", "ញញួរចៅក្រម", "Judicial Gavel"),
        ("constitution_book", "សៀវភៅរដ្ឋធម្មនុញ្ញ", "Constitution Book"),
        ("courthouse", "វិមានតុលាការ", "Courthouse Pillars"),
        ("royal_seal", "ត្រាផ្លូវការ", "Official Seal"),
        ("contract_sign", "កិច្ចសន្យាផ្លូវច្បាប់", "Signed Legal Contract"),
        ("law_code", "ក្រមព្រហ្មទណ្ឌ & រដ្ឋប្បវេណី", "Statutory Law Code"),
        ("shield_rights", "ខែលការពារសិទ្ធិមនុស្ស", "Rights Protection Shield"),
        ("decree_scroll", "រមូរព្រះរាជក្រឹត្យ", "Legal Decree Scroll"),
        ("evidence_folder", "សំណុំរឿងក្តី", "Case Dossier"),
        ("verdict_stamp", "សាលក្រមស្ថាពរ", "Verified Verdict"),
        ("compliance_ring", "រង្វង់អនុលោមភាព", "Compliance Ring"),
        ("pillar_justice", "សសរស្តម្ភនីតិរដ្ឋ", "Rule of Law Pillar"),
    ]
    for idx_v, (lk, l_km, l_en) in enumerate(legal_items):
        for tone_idx, tone_km in enumerate(("មាស", "ខៀវរដ្ឋបាល", "ក្រហមហង្ស", "ទំនើប")):
            _add("legal_objects", "legal_object", f"{lk}_t{tone_idx}", f"{l_km} ({tone_km})", f"{l_en} v{tone_idx + 1}", ("law", "audit_eval"), lk, badge=str(tone_idx))

    # 8. Work & Study Tools (`ឧបករណ៍ការងារ & សិក្សា`) (52)
    tool_items = [
        ("gears_sync", "ស្ពឺដំណើរការព្រមគ្នា", "Synchronized Gears"),
        ("microscope", "មីក្រូទស្សន៍ស្រាវជ្រាវ", "Research Microscope"),
        ("telescope", "កែវយឹតទស្សនវិស័យ", "Vision Telescope"),
        ("compass", "ត្រីវិស័យយុទ្ធសាស្ត្រ", "Strategy Compass"),
        ("laptop_code", "កុំព្យូទ័រឌីជីថល", "Smart Laptop"),
        ("clipboard_check", "បញ្ជីត្រួតពិនិត្យ", "Audit Clipboard"),
        ("pen_draft", "ប៊ិកតាក់តែងឯកសារ", "Drafting Pen"),
        ("books_stack", "គំនរសៀវភៅចំណេះដឹង", "Knowledge Books"),
        ("chalkboard", "ក្តារខៀនបង្រៀន", "Teaching Board"),
        ("briefcase", "កាបូបការងារ", "Executive Briefcase"),
        ("calendar_plan", "ប្រតិទិនផែនការ", "Milestone Calendar"),
        ("hourglass", "នាឡិកាខ្សាច់ពេលវេលា", "Timeline Hourglass"),
        ("checklist", "ផែនទីការងារ", "Work Checklist"),
    ]
    for tk, t_km, t_en in tool_items:
        for style_i, style_km in enumerate(("ស្តង់ដា", "ពន្លឺ", "គំនូរជីវចល", "ការិយាល័យ")):
            _add("tools", "tool", f"{tk}_s{style_i}", f"{t_km} ({style_km})", f"{t_en} Style {style_i + 1}", ("management", "education", "audit_eval", "tech"), tk, badge=str(style_i))

    # 9. Business, Economics, Accounting & Data Objects (`វត្ថុអាជីវកម្ម & ទិន្នន័យ`) (52)
    biz_items = [
        ("rising_bars", "ក្រាហ្វិកកំណើនសេដ្ឋកិច្ច", "Rising Bar Chart"),
        ("donut_analytics", "ដ្យាក្រាមវិភាគទិន្នន័យ", "Donut Analytics"),
        ("radar_audit", "រ៉ាដាសវនកម្ម 360°", "360° Audit Radar"),
        ("gauge_eval", "កុងទ័រវាយតម្លៃគុណភាព", "Evaluation Gauge"),
        ("coins_growth", "កំណើនហិរញ្ញវត្ថុ", "Coin Stack Growth"),
        ("bullseye", "គោលដៅទីផ្សារ", "Marketing Bullseye"),
        ("rocket", "សន្ទុះនវានុវត្តន៍", "Growth Rocket"),
        ("lightbulb", "គំនិតច្នៃប្រឌិតថ្មី", "Innovation Bulb"),
        ("trophy_win", "ពានរង្វាន់ឧត្តមភាព", "Excellence Trophy"),
        ("globe_net", "បណ្តាញសកលភាវូបនីយកម្ម", "Global Network"),
        ("megaphone", "ការផ្សព្វផ្សាយទីផ្សារ", "Campaign Megaphone"),
        ("shield_vault", "សុវត្ថិភាពហិរញ្ញវត្ថុ", "Fiscal Shield"),
        ("speedometer", "សូចនាករ KPI", "KPI Speedometer"),
    ]
    for bk, b_km, b_en in biz_items:
        for st_i, st_km in enumerate(("រីកចម្រើន", "វិភាគ", "ប្រណីត", "ទំនើប")):
            _add("business_objects", "business", f"{bk}_b{st_i}", f"{b_km} ({st_km})", f"{b_en} v{st_i + 1}", ("economics", "finance", "accounting", "marketing", "data_analysis", "data_evaluation", "audit_eval"), bk, badge=str(st_i))

    # 10. Modernized Khmer Animated Motifs (`ក្បាច់ម៉ូតបែបខ្មែរកែច្នៃ Animation`) (52)
    kh_items = [
        ("romduol_spin", "ផ្ការំដួលរីករស់រវើក", "Animated Romduol Flower"),
        ("lotus_bloom", "ផ្កាឈូកកែច្នៃ", "Blooming Khmer Lotus"),
        ("angkor_towers", "ប្រាង្គប្រាសាទអង្គរភ្លឺ", "Glowing Angkor Spires"),
        ("kbach_medallion", "មេដាយក្បាច់ខ្មែរ", "Kbach Star Medallion"),
        ("bayon_halo", "រស្មីបាយ័ន", "Bayon Halo Emblem"),
        ("mekong_waves", "រលកទន្លេមេគង្គ", "Mekong Ripple Crest"),
        ("royal_crest", "សញ្ញាកិត្តិយសមាស", "Royal Gold Crest"),
        ("naga_arch", "ក្បាច់ភ្ញីទេសទំនើប", "Modernized Kbach Arch"),
        ("palm_sunrise", "ដើមត្នោតពេលព្រឹក", "Cambodia Palm Sunrise"),
        ("silk_ribbon", "ហូលផាមួងឌីជីថល", "Khmer Silk Wave"),
        ("candle_flame", "ទៀនជ័យបញ្ញាញាណ", "Wisdom Flame"),
        ("lantern_fest", "គោមមាសភ្លឺថ្លា", "Golden Lantern"),
        ("diamond_kbach", "ពេជ្រក្បាច់ច្នៃ", "Diamond Kbach Aura"),
    ]
    for kk, k_km, k_en in kh_items:
        for m_i, m_km in enumerate(("មាសអង្គរ", "ខៀវមេឃ", "បៃតងត្បូង", "ក្រហមប្រណីត")):
            _add("khmer_animated", "khmer_motif", f"{kk}_k{m_i}", f"{k_km} ({m_km})", f"{k_en} v{m_i + 1}", ("general", "law", "education", "management"), kk, badge=str(m_i))

    return catalog


VISUAL_ASSET_CATALOG: dict[str, dict] = _build_visual_asset_catalog()


def get_visual_catalog_count() -> int:
    return len(VISUAL_ASSET_CATALOG)


def list_visual_assets(category: str | None = None) -> list[dict]:
    items = list(VISUAL_ASSET_CATALOG.values())
    if category:
        items = [it for it in items if it["category"] == category]
    return items


def pick_auto_visuals_for_deck(domain: str, mode: str, deck_len: int) -> list[str]:
    """
    Intelligently pick a diverse sequence of unique animated characters, animals,
    legal/business objects, tools, and Khmer motifs matching the document domain & mode.
    """
    dom = (domain or "general").strip().lower()
    if dom == "auto":
        dom = "general"

    by_cat: dict[str, list[str]] = {}
    for aid, meta in VISUAL_ASSET_CATALOG.items():
        score = 2 if dom in meta["domains"] else 0
        if mode == "teaching" and meta["category"] in ("kids", "students", "animals", "tools"):
            score += 2
        if dom == "law" and meta["category"] in ("lawyers", "legal_objects"):
            score += 3
        if score > 0 or meta["category"] in ("khmer_animated", "business_objects", "tools", "animals"):
            by_cat.setdefault(meta["category"], []).append(aid)

    # Round-robin across categories prioritized by domain/mode
    if dom == "law":
        order = ["lawyers", "legal_objects", "khmer_animated", "animals", "workers", "tools", "adults"]
    elif dom in ("audit_eval", "accounting", "finance", "economics", "marketing", "data_analysis", "data_evaluation"):
        order = ["workers", "business_objects", "tools", "animals", "adults", "khmer_animated", "legal_objects"]
    elif mode == "teaching" or dom == "education":
        order = ["students", "kids", "animals", "tools", "khmer_animated", "adults", "business_objects"]
    else:
        order = ["adults", "workers", "business_objects", "animals", "tools", "khmer_animated", "students", "legal_objects"]

    picks: list[str] = []
    need = max(12, deck_len + 4)
    step = 0
    while len(picks) < need and step < 120:
        cat = order[step % len(order)]
        pool = by_cat.get(cat) or [k for k, v in VISUAL_ASSET_CATALOG.items() if v["category"] == cat]
        if pool:
            idx = (step * 7 + (len(picks) * 3)) % len(pool)
            cand = pool[idx]
            if cand not in picks or len(picks) > len(VISUAL_ASSET_CATALOG) // 2:
                picks.append(cand)
        step += 1
    return picks


def get_visual_asset_gif(
    asset_id: str,
    primary_rgb: tuple[int, int, int],
    secondary_rgb: tuple[int, int, int],
    accent_rgb: tuple[int, int, int],
    bg_rgb: tuple[int, int, int] = (248, 250, 252),
) -> bytes:
    """
    Lazily render & cache a looping 14-frame animated GIF for any of the 520+ visual assets.
    """
    meta = VISUAL_ASSET_CATALOG.get(asset_id)
    if not meta:
        return get_domain_mascot_gif("general", primary_rgb, secondary_rgb, accent_rgb, bg_rgb)

    path = _cache_key("vis500_gif_v1", asset_id, primary_rgb, secondary_rgb, accent_rgb, bg_rgb)
    if path.exists():
        return path.read_bytes()

    archetype = meta["archetype"]
    prop = meta["prop"]
    hair_style = meta.get("hair_style", "neat")
    badge = meta.get("badge", "")

    size = 220
    scale = 2
    W = size * scale
    H = W
    frames: list[Image.Image] = []
    num_frames = 14

    white = (255, 255, 255)
    gold = (234, 179, 8)
    skin = (255, 224, 189)
    skin_shade = (240, 198, 158)
    hair_col = (24, 32, 50)
    soft_circle = _blend(bg_rgb, primary_rgb, 0.11)
    ring_col = _blend(bg_rgb, secondary_rgb, 0.45)

    for f in range(num_frames):
        t = f / num_frames
        phase = t * 2.0 * math.pi
        bob = math.sin(phase) * 9.0
        blink = f in (8, 9)

        im = Image.new("RGBA", (W, H), _rgba(bg_rgb, 255))
        d = ImageDraw.Draw(im)

        pulse_r = 198 + math.sin(phase) * 7
        d.ellipse((W / 2 - pulse_r, H / 2 - pulse_r, W / 2 + pulse_r, H / 2 + pulse_r), fill=_rgba(soft_circle, 255), outline=_rgba(ring_col, 255), width=5)

        cx, cy = W * 0.50, H * 0.54 + bob

        if archetype == "character":
            # Ground shadow + body + role attire
            sh_w = 96 - bob * 0.6
            d.ellipse((cx - sh_w, H * 0.86, cx + sh_w, H * 0.90), fill=_rgba(_blend(bg_rgb, (15, 23, 42), 0.14), 255))
            suit_col = (18, 22, 34) if badge in ("robe", "gavel") else primary_rgb
            is_kid = "kid_" in hair_style
            head_r = 76 if is_kid else 68
            body_w = 58 if is_kid else 72
            d.rounded_rectangle((cx - body_w, cy + 14, cx + body_w, cy + 124), radius=34, fill=_rgba(suit_col, 255))
            d.polygon([(cx - 24, cy + 14), (cx + 24, cy + 14), (cx, cy + 58)], fill=_rgba(white, 255))
            if badge in ("robe", "gavel"):
                d.polygon([(cx - 12, cy + 16), (cx + 12, cy + 16), (cx + 8, cy + 72), (cx - 8, cy + 72)], fill=_rgba(white, 255))
            else:
                d.polygon([(cx - 9, cy + 34), (cx + 9, cy + 34), (cx + 12, cy + 98), (cx, cy + 112), (cx - 12, cy + 98)], fill=_rgba(secondary_rgb, 255))
            # Waving arm
            ax = cx - 96 + math.sin(phase) * 14
            ay = cy + 6 - math.cos(phase) * 18
            d.line([(cx - body_w + 8, cy + 40), (ax, ay)], fill=_rgba(suit_col, 255), width=24)
            d.ellipse((ax - 15, ay - 15, ax + 15, ay + 15), fill=_rgba(skin, 255))
            # Right arm
            d.line([(cx + body_w - 8, cy + 40), (cx + 98, cy + 52 + math.sin(phase) * 6)], fill=_rgba(suit_col, 255), width=24)
            d.ellipse((cx + 84, cy + 38 + math.sin(phase) * 6, cx + 112, cy + 66 + math.sin(phase) * 6), fill=_rgba(skin, 255))
            # Hair back if female
            if "girl" in hair_style or "woman" in hair_style:
                d.rounded_rectangle((cx - head_r - 10, cy - 115, cx + head_r + 10, cy + 18), radius=36, fill=_rgba(hair_col, 255))
            # Head + ears
            d.ellipse((cx - head_r, cy - 114, cx + head_r, cy + 24), fill=_rgba(skin, 255))
            d.ellipse((cx - head_r - 10, cy - 56, cx - head_r + 10, cy - 28), fill=_rgba(skin_shade, 255))
            d.ellipse((cx + head_r - 10, cy - 56, cx + head_r + 10, cy - 28), fill=_rgba(skin_shade, 255))
            d.pieslice((cx - head_r - 2, cy - 122, cx + head_r + 2, cy - 12), start=185, end=355, fill=_rgba(hair_col, 255))
            # Graduation cap for students
            if "student_" in hair_style or prop == "grad_cap":
                d.polygon([(cx, cy - 148), (cx + 76, cy - 120), (cx, cy - 94), (cx - 76, cy - 120)], fill=_rgba(primary_rgb, 255))
                d.line([(cx + 66, cy - 118), (cx + 72 + math.sin(phase) * 7, cy - 82)], fill=_rgba(gold, 255), width=6)
            # Eyes + smile
            if blink:
                d.line([(cx - 36, cy - 48), (cx - 16, cy - 48)], fill=_rgba(hair_col, 255), width=6)
                d.line([(cx + 16, cy - 48), (cx + 36, cy - 48)], fill=_rgba(hair_col, 255), width=6)
            else:
                d.ellipse((cx - 36, cy - 58, cx - 16, cy - 36), fill=_rgba(hair_col, 255))
                d.ellipse((cx + 16, cy - 58, cx + 36, cy - 36), fill=_rgba(hair_col, 255))
                d.ellipse((cx - 32, cy - 54, cx - 25, cy - 46), fill=_rgba(white, 255))
                d.ellipse((cx + 20, cy - 54, cx + 27, cy - 46), fill=_rgba(white, 255))
            d.arc((cx - 22, cy - 32, cx + 22, cy - 2), start=20, end=160, fill=_rgba((180, 60, 70), 255), width=6)
            # Floating domain badge on top right
            px, py = W * 0.78, H * 0.30 + math.cos(phase) * 8
            d.ellipse((px - 38, py - 38, px + 38, py + 38), fill=_rgba(gold if badge in ("robe", "gavel", "trophy") else accent_rgb, 255), outline=_rgba(white, 255), width=5)
            _draw_star(d, px, py, 22, 10, 5, f * 12, _rgba(white, 255))

        elif archetype == "animal":
            sp_name = prop.split(":")[0]
            mode_tag = prop.split(":")[1] if ":" in prop else "sparkle"
            body_cols = {
                "owl": (120, 82, 52), "lion": (217, 119, 6), "elephant": (100, 116, 139),
                "rabbit": (241, 245, 249), "fox": (234, 88, 12), "panda": (30, 41, 59),
                "eagle": (92, 64, 51), "dolphin": (14, 165, 233), "butterfly": accent_rgb,
                "turtle": (22, 163, 74), "bee": (250, 204, 21), "deer": (180, 83, 9), "cat": (249, 115, 22),
            }
            acol = body_cols.get(sp_name, primary_rgb)
            # Rounded adorable mascot animal
            d.ellipse((cx - 95, H * 0.85, cx + 95, H * 0.89), fill=_rgba(_blend(bg_rgb, (15, 23, 42), 0.14), 255))
            # Ears / wings / mane animated by bob
            ear_wag = math.sin(phase) * 10
            if sp_name in ("rabbit", "cat", "fox", "deer"):
                eh = 95 if sp_name == "rabbit" else 55
                d.polygon([(cx - 65, cy - 45), (cx - 45, cy - 75 - eh + ear_wag), (cx - 18, cy - 55)], fill=_rgba(acol, 255))
                d.polygon([(cx + 65, cy - 45), (cx + 45, cy - 75 - eh - ear_wag), (cx + 18, cy - 55)], fill=_rgba(acol, 255))
            elif sp_name == "lion":
                for mi in range(12):
                    ang = math.radians(mi * 30 + f * 6)
                    mx, my = cx + math.cos(ang) * 96, cy - 20 + math.sin(ang) * 96
                    d.ellipse((mx - 26, my - 26, mx + 26, my + 26), fill=_rgba((146, 64, 14), 255))
            elif sp_name in ("owl", "eagle", "butterfly", "bee"):
                fl = math.sin(phase) * 24
                d.pieslice((cx - 155, cy - 45 + fl, cx - 35, cy + 75 + fl), 90, 270, fill=_rgba(secondary_rgb, 255))
                d.pieslice((cx + 35, cy - 45 + fl, cx + 155, cy + 75 + fl), -90, 90, fill=_rgba(secondary_rgb, 255))
            elif sp_name == "elephant":
                d.ellipse((cx - 135, cy - 70, cx - 55, cy + 35), fill=_rgba(acol, 255))
                d.ellipse((cx + 55, cy - 70, cx + 135, cy + 35), fill=_rgba(acol, 255))
            # Main plush body + head
            d.ellipse((cx - 82, cy - 10, cx + 82, cy + 122), fill=_rgba(acol, 255), outline=_rgba(white, 255), width=5)
            d.ellipse((cx - 88, cy - 102, cx + 88, cy + 38), fill=_rgba(white if sp_name == "panda" else acol, 255), outline=_rgba(primary_rgb, 200), width=4)
            # Belly highlight
            d.ellipse((cx - 46, cy + 25, cx + 46, cy + 104), fill=_rgba(white, 210))
            # Eyes
            eye_col = white if sp_name == "panda" else hair_col
            if sp_name == "panda":
                d.ellipse((cx - 56, cy - 66, cx - 14, cy - 22), fill=_rgba(hair_col, 255))
                d.ellipse((cx + 14, cy - 66, cx + 56, cy - 22), fill=_rgba(hair_col, 255))
            if not blink:
                d.ellipse((cx - 44, cy - 56, cx - 22, cy - 32), fill=_rgba(eye_col, 255))
                d.ellipse((cx + 22, cy - 56, cx + 44, cy - 32), fill=_rgba(eye_col, 255))
                d.ellipse((cx - 38, cy - 52, cx - 30, cy - 44), fill=_rgba(gold if sp_name == "panda" else white, 255))
                d.ellipse((cx + 28, cy - 52, cx + 36, cy - 44), fill=_rgba(gold if sp_name == "panda" else white, 255))
            else:
                d.line([(cx - 44, cy - 44), (cx - 22, cy - 44)], fill=_rgba(eye_col, 255), width=6)
                d.line([(cx + 22, cy - 44), (cx + 44, cy - 44)], fill=_rgba(eye_col, 255), width=6)
            if sp_name in ("owl", "eagle"):
                d.polygon([(cx - 12, cy - 26), (cx + 12, cy - 26), (cx, cy - 6)], fill=_rgba(gold, 255))
            else:
                d.ellipse((cx - 14, cy - 26, cx + 14, cy - 10), fill=_rgba((51, 65, 85), 255))
                d.arc((cx - 22, cy - 18, cx + 22, cy + 6), 20, 160, fill=_rgba((180, 60, 70), 255), width=5)
            if mode_tag == "crown":
                d.polygon([(cx - 38, cy - 96), (cx - 26, cy - 134), (cx, cy - 108), (cx + 26, cy - 134), (cx + 38, cy - 96)], fill=_rgba(gold, 255))
            elif mode_tag == "glasses":
                d.ellipse((cx - 56, cy - 64, cx - 10, cy - 24), outline=_rgba(primary_rgb, 255), width=5)
                d.ellipse((cx + 10, cy - 64, cx + 56, cy - 24), outline=_rgba(primary_rgb, 255), width=5)
                d.line([(cx - 10, cy - 44), (cx + 10, cy - 44)], fill=_rgba(primary_rgb, 255), width=5)

        elif archetype == "legal_object":
            # Scales / Gavel / Shield / Book animated crisply
            tilt = math.sin(phase) * 20
            if prop in ("scales_gold", "compliance_ring"):
                d.rounded_rectangle((cx - 88, cy + 88, cx + 88, cy + 114), radius=10, fill=_rgba(primary_rgb, 255))
                d.rectangle((cx - 10, cy - 115, cx + 10, cy + 90), fill=_rgba(gold, 255))
                lx, ly = cx - 120, cy - 88 + tilt
                rx, ry = cx + 120, cy - 88 - tilt
                d.line([(lx, ly), (rx, ry)], fill=_rgba(gold, 255), width=12)
                for px, py in ((lx + 14, ly), (rx - 14, ry)):
                    d.line([(px, py), (px - 36, py + 94)], fill=_rgba(primary_rgb, 255), width=4)
                    d.line([(px, py), (px + 36, py + 94)], fill=_rgba(primary_rgb, 255), width=4)
                    d.pieslice((px - 44, py + 72, px + 44, py + 122), 0, 180, fill=_rgba(accent_rgb, 255), outline=_rgba(gold, 255), width=4)
            elif prop in ("gavel_strike", "verdict_stamp"):
                strike = abs(math.sin(phase)) * 24
                d.rounded_rectangle((cx - 90, cy + 72, cx + 90, cy + 104), radius=12, fill=_rgba(primary_rgb, 255))
                d.line([(cx - 85, cy + 40 - strike), (cx + 42, cy - 68 - strike)], fill=_rgba((120, 53, 15), 255), width=18)
                d.rounded_rectangle((cx + 10, cy - 112 - strike, cx + 92, cy - 32 - strike), radius=14, fill=_rgba(gold, 255), outline=_rgba((120, 53, 15), 255), width=5)
                if strike < 6:
                    d.ellipse((cx - 56, cy + 40, cx + 56, cy + 84), outline=_rgba(secondary_rgb, 255), width=5)
            else:
                # Shield / Book / Courthouse pillar
                d.rounded_rectangle((cx - 86, cy - 105, cx + 86, cy + 98), radius=18, fill=_rgba(primary_rgb, 255), outline=_rgba(gold, 255), width=7)
                d.rounded_rectangle((cx - 64, cy - 75, cx + 64, cy + 70), radius=12, fill=_rgba(white, 255))
                _draw_star(d, cx, cy - 10, 34, 15, 5, f * 9, _rgba(gold, 255))
                for li in range(3):
                    yy = cy + 36 + li * 16
                    d.line([(cx - 42, yy), (cx + 42, yy)], fill=_rgba(secondary_rgb, 255), width=6)

        elif archetype == "khmer_motif":
            # Spinning Romduol / Lotus / Kbach Star Medallion
            petals = 8 if "kbach" in prop or "lotus" in prop else 6
            spin = f * (360.0 / num_frames / 2.0)
            for p_i in range(petals):
                ang = spin + p_i * (360.0 / petals)
                _draw_khmer_lotus_petal(d, cx, cy, 138, 62, ang, _rgba(secondary_rgb if p_i % 2 else primary_rgb, 255), _rgba(gold, 255))
            _draw_star(d, cx, cy, 56 + math.sin(phase) * 5, 24, petals, -spin, _rgba(gold, 255))
            d.ellipse((cx - 22, cy - 22, cx + 22, cy + 22), fill=_rgba(primary_rgb, 255), outline=_rgba(gold, 255), width=4)

        else:
            # Business / Data / Work & Study Tool Animations
            if "gear" in prop:
                _draw_gear(d, cx - 36, cy - 24, 78, 34, 8, f * 18, _rgba(primary_rgb, 255), _rgba(bg_rgb, 255))
                _draw_gear(d, cx + 52, cy + 34, 62, 26, 8, -f * 18 + 22, _rgba(secondary_rgb, 255), _rgba(bg_rgb, 255))
            elif "bar" in prop or "coins" in prop or "kpi" in prop:
                for bi in range(4):
                    bh = 44 + (bi + 1) * 26 + math.sin(phase + bi) * 14
                    bx = cx - 96 + bi * 52
                    d.rounded_rectangle((bx, cy + 92 - bh, bx + 36, cy + 92), radius=8, fill=_rgba(secondary_rgb if bi == 3 else (accent_rgb if bi % 2 else primary_rgb), 255))
            elif "radar" in prop or "bullseye" in prop or "compass" in prop:
                for rr, col in ((112, primary_rgb), (76, white), (44, accent_rgb)):
                    rp = rr + math.sin(phase) * 4
                    d.ellipse((cx - rp, cy - rp, cx + rp, cy + rp), fill=_rgba(col, 255))
                ang = phase
                d.line([(cx, cy), (cx + math.cos(ang) * 95, cy + math.sin(ang) * 95)], fill=_rgba(gold, 255), width=9)
            else:
                # Knowledge book / clipboard / laptop / innovation glowing star
                d.rounded_rectangle((cx - 88, cy - 86, cx + 88, cy + 86), radius=24, fill=_rgba(white, 255), outline=_rgba(primary_rgb, 255), width=6)
                d.rounded_rectangle((cx - 46, cy - 102, cx + 46, cy - 72), radius=10, fill=_rgba(secondary_rgb, 255))
                for li in range(3):
                    yy = cy - 42 + li * 34
                    w_bar = 104 - (li * 14) + math.sin(phase + li) * 8
                    d.line([(cx - 56, yy), (cx - 56 + w_bar, yy)], fill=_rgba(accent_rgb if li == 1 else primary_rgb, 255), width=11)
                chk_r = 28 + math.sin(phase) * 4
                d.ellipse((cx + 58 - chk_r, cy + 52 - chk_r, cx + 58 + chk_r, cy + 52 + chk_r), fill=_rgba((16, 185, 129), 255), outline=_rgba(white, 255), width=4)
                d.line([(cx + 46, cy + 52), (cx + 55, cy + 62), (cx + 72, cy + 42)], fill=_rgba(white, 255), width=6)

        frames.append(im.resize((size, size), Image.Resampling.LANCZOS))

    return _save_animated_gif(frames, path, duration_ms=90)
