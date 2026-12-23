#!/usr/bin/env python3
"""
Official Multi-Library Vector Icon Engine (Default: Phosphor Regular `ph`).
Supports batch SVG fetching via Iconify JSON API (`ph`, `tabler`, `lucide`,
`icon-park-outline`, or explicit `"prefix:slug"` syntax), local SVG/PNG disk caching
under `resources/icon_cache/`, crisp `resvg_py` rasterization, and seamless
offline fallback to 4x-supersampled PIL drawers.
"""

from __future__ import annotations

import io
import json
import math
from pathlib import Path
import re
import sys
import time
from typing import Callable
import urllib.request

from PIL import Image, ImageDraw
from pptx.util import Inches

try:
    import resvg_py
except Exception:  # pragma: no cover - optional runtime fallback
    resvg_py = None

from pptx_core import add_rect

_ICON_CACHE: dict[tuple[str, str, str, int], bytes] = {}
_DISK_CACHE_DIR = Path(__file__).resolve().parent.parent / "resources" / "icon_cache"
DEFAULT_ICON_LIBRARY = "ph"

LEGACY_PH_ALIASES: dict[str, str] = {
    "shield": "shield-check",
    "shield_alert": "shield-warning",
    "layers": "stack",
    "users": "users-three",
    "wrench": "hammer",
    "check_circle": "check-circle",
    "award": "medal",
    "rocket": "rocket-launch",
    "blocks": "cube",
    "compass": "compass",
    "target": "target",
    "heart": "heart",
    "sparkles": "sparkle",
    "grid": "squares-four",
    "clock": "clock",
    "refresh": "arrows-clockwise",
    "eye": "eye",
    "sliders": "sliders-horizontal",
    "cube": "cube",
    "map_pin": "map-pin",
    "activity": "pulse",
}


def _hex_rgba(hex_str: str, alpha: int = 255) -> tuple[int, int, int, int]:
    s = hex_str.strip().lstrip("#")
    return (int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16), alpha)


def _line_pts(draw: ImageDraw.ImageDraw, pts: list[tuple[float, float]], c, w: int) -> None:
    """Draw multi-segment polyline with rounded cap dots at joints/endpoints."""
    r = max(1, w // 2)
    for i in range(len(pts) - 1):
        draw.line([pts[i], pts[i + 1]], fill=c, width=w)
    for x, y in pts:
        draw.ellipse([x - r, y - r, x + r, y + r], fill=c)


def _p(norm_x: float, norm_y: float, S: int = 512) -> tuple[float, float]:
    return (norm_x * S, norm_y * S)


def _draw_shield(d, c, w, S=512):
    pts = [
        _p(0.50, 0.14, S), _p(0.80, 0.24, S), _p(0.80, 0.48, S),
        _p(0.75, 0.69, S), _p(0.50, 0.86, S), _p(0.25, 0.69, S),
        _p(0.20, 0.48, S), _p(0.20, 0.24, S), _p(0.50, 0.14, S),
    ]
    _line_pts(d, pts, c, w)


def _draw_shield_alert(d, c, w, S=512):
    _draw_shield(d, c, w, S)
    _line_pts(d, [_p(0.50, 0.34, S), _p(0.50, 0.54, S)], c, w)
    r = int(w * 0.65)
    cx, cy = _p(0.50, 0.66, S)
    d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=c)


def _draw_layers(d, c, w, S=512):
    top = [_p(0.50, 0.16, S), _p(0.86, 0.33, S), _p(0.50, 0.50, S), _p(0.14, 0.33, S), _p(0.50, 0.16, S)]
    _line_pts(d, top, c, w)
    _line_pts(d, [_p(0.14, 0.50, S), _p(0.50, 0.67, S), _p(0.86, 0.50, S)], c, w)
    _line_pts(d, [_p(0.14, 0.67, S), _p(0.50, 0.84, S), _p(0.86, 0.67, S)], c, w)


def _draw_users(d, c, w, S=512):
    d.ellipse([0.24 * S, 0.18 * S, 0.50 * S, 0.44 * S], outline=c, width=w)
    d.arc([0.12 * S, 0.52 * S, 0.62 * S, 0.92 * S], start=180, end=360, fill=c, width=w)
    d.arc([0.52 * S, 0.20 * S, 0.74 * S, 0.42 * S], start=270, end=90, fill=c, width=w)
    d.arc([0.56 * S, 0.54 * S, 0.88 * S, 0.90 * S], start=220, end=355, fill=c, width=w)


def _draw_wrench(d, c, w, S=512):
    _line_pts(d, [_p(0.24, 0.78, S), _p(0.56, 0.46, S)], c, w + 4)
    d.arc([0.48 * S, 0.14 * S, 0.84 * S, 0.50 * S], start=35, end=270, fill=c, width=w)
    _line_pts(d, [_p(0.66, 0.32, S), _p(0.80, 0.18, S)], c, w)
    _line_pts(d, [_p(0.66, 0.32, S), _p(0.52, 0.32, S)], c, w)


def _draw_check_circle(d, c, w, S=512):
    d.ellipse([0.14 * S, 0.14 * S, 0.86 * S, 0.86 * S], outline=c, width=w)
    _line_pts(d, [_p(0.32, 0.52, S), _p(0.45, 0.65, S), _p(0.70, 0.36, S)], c, w)


def _draw_award(d, c, w, S=512):
    d.ellipse([0.24 * S, 0.12 * S, 0.76 * S, 0.64 * S], outline=c, width=w)
    d.ellipse([0.36 * S, 0.24 * S, 0.64 * S, 0.52 * S], outline=c, width=max(w - 4, 8))
    _line_pts(d, [_p(0.36, 0.60, S), _p(0.28, 0.88, S), _p(0.50, 0.78, S), _p(0.72, 0.88, S), _p(0.64, 0.60, S)], c, w)


def _draw_rocket(d, c, w, S=512):
    _line_pts(d, [_p(0.26, 0.62, S), _p(0.52, 0.20, S), _p(0.80, 0.18, S), _p(0.78, 0.46, S), _p(0.38, 0.74, S), _p(0.26, 0.62, S)], c, w)
    _line_pts(d, [_p(0.34, 0.48, S), _p(0.18, 0.50, S), _p(0.26, 0.62, S)], c, w)
    _line_pts(d, [_p(0.52, 0.66, S), _p(0.50, 0.82, S), _p(0.38, 0.74, S)], c, w)
    d.ellipse([0.52 * S, 0.34 * S, 0.66 * S, 0.48 * S], outline=c, width=max(w - 6, 8))
    _line_pts(d, [_p(0.24, 0.76, S), _p(0.16, 0.84, S)], c, w)


def _draw_blocks(d, c, w, S=512):
    for x0, y0, x1, y1 in [
        (0.16, 0.16, 0.44, 0.44),
        (0.56, 0.16, 0.84, 0.44),
        (0.16, 0.56, 0.44, 0.84),
        (0.56, 0.56, 0.84, 0.84),
    ]:
        d.rounded_rectangle([x0 * S, y0 * S, x1 * S, y1 * S], radius=int(0.05 * S), outline=c, width=w)


def _draw_compass(d, c, w, S=512):
    d.ellipse([0.14 * S, 0.14 * S, 0.86 * S, 0.86 * S], outline=c, width=w)
    _line_pts(d, [_p(0.64, 0.36, S), _p(0.56, 0.56, S), _p(0.36, 0.64, S), _p(0.44, 0.44, S), _p(0.64, 0.36, S)], c, w)


def _draw_target(d, c, w, S=512):
    d.ellipse([0.14 * S, 0.14 * S, 0.86 * S, 0.86 * S], outline=c, width=w)
    d.ellipse([0.28 * S, 0.28 * S, 0.72 * S, 0.72 * S], outline=c, width=w)
    d.ellipse([0.42 * S, 0.42 * S, 0.58 * S, 0.58 * S], fill=c)


def _draw_heart(d, c, w, S=512):
    pts = [
        _p(0.50, 0.82, S), _p(0.18, 0.52, S), _p(0.16, 0.34, S),
        _p(0.28, 0.20, S), _p(0.42, 0.22, S), _p(0.50, 0.32, S),
        _p(0.58, 0.22, S), _p(0.72, 0.20, S), _p(0.84, 0.34, S),
        _p(0.82, 0.52, S), _p(0.50, 0.82, S),
    ]
    _line_pts(d, pts, c, w)


def _draw_sparkles(d, c, w, S=512):
    star = [
        _p(0.46, 0.14, S), _p(0.54, 0.40, S), _p(0.80, 0.48, S),
        _p(0.54, 0.56, S), _p(0.46, 0.82, S), _p(0.38, 0.56, S),
        _p(0.12, 0.48, S), _p(0.38, 0.40, S), _p(0.46, 0.14, S),
    ]
    _line_pts(d, star, c, w)
    _line_pts(d, [_p(0.78, 0.14, S), _p(0.78, 0.30, S)], c, w)
    _line_pts(d, [_p(0.70, 0.22, S), _p(0.86, 0.22, S)], c, w)


def _draw_grid(d, c, w, S=512):
    d.rounded_rectangle([0.16 * S, 0.16 * S, 0.84 * S, 0.84 * S], radius=int(0.06 * S), outline=c, width=w)
    _line_pts(d, [_p(0.50, 0.16, S), _p(0.50, 0.84, S)], c, w)
    _line_pts(d, [_p(0.16, 0.50, S), _p(0.84, 0.50, S)], c, w)


def _draw_clock(d, c, w, S=512):
    d.ellipse([0.14 * S, 0.14 * S, 0.86 * S, 0.86 * S], outline=c, width=w)
    _line_pts(d, [_p(0.50, 0.28, S), _p(0.50, 0.50, S), _p(0.66, 0.60, S)], c, w)


def _draw_refresh(d, c, w, S=512):
    d.arc([0.16 * S, 0.16 * S, 0.84 * S, 0.84 * S], start=20, end=170, fill=c, width=w)
    d.arc([0.16 * S, 0.16 * S, 0.84 * S, 0.84 * S], start=200, end=350, fill=c, width=w)
    _line_pts(d, [_p(0.72, 0.24, S), _p(0.84, 0.34, S), _p(0.68, 0.40, S)], c, w)
    _line_pts(d, [_p(0.28, 0.76, S), _p(0.16, 0.66, S), _p(0.32, 0.60, S)], c, w)


def _draw_eye(d, c, w, S=512):
    d.arc([0.10 * S, 0.22 * S, 0.90 * S, 0.78 * S], start=205, end=335, fill=c, width=w)
    d.arc([0.10 * S, 0.22 * S, 0.90 * S, 0.78 * S], start=25, end=155, fill=c, width=w)
    _line_pts(d, [_p(0.12, 0.50, S), _p(0.20, 0.38, S)], c, w)
    _line_pts(d, [_p(0.88, 0.50, S), _p(0.80, 0.38, S)], c, w)
    d.ellipse([0.38 * S, 0.38 * S, 0.62 * S, 0.62 * S], outline=c, width=w)


def _draw_sliders(d, c, w, S=512):
    for y_f, kx in [(0.26, 0.36), (0.50, 0.66), (0.74, 0.44)]:
        _line_pts(d, [_p(0.14, y_f, S), _p(0.86, y_f, S)], c, w)
        d.ellipse([(kx - 0.08) * S, (y_f - 0.08) * S, (kx + 0.08) * S, (y_f + 0.08) * S], fill=(0, 0, 0, 0), outline=c, width=w)


def _draw_cube(d, c, w, S=512):
    _line_pts(d, [_p(0.50, 0.14, S), _p(0.82, 0.32, S), _p(0.82, 0.68, S), _p(0.50, 0.86, S), _p(0.18, 0.68, S), _p(0.18, 0.32, S), _p(0.50, 0.14, S)], c, w)
    _line_pts(d, [_p(0.18, 0.32, S), _p(0.50, 0.50, S), _p(0.82, 0.32, S)], c, w)
    _line_pts(d, [_p(0.50, 0.50, S), _p(0.50, 0.86, S)], c, w)


def _draw_map_pin(d, c, w, S=512):
    d.arc([0.22 * S, 0.14 * S, 0.78 * S, 0.68 * S], start=165, end=15, fill=c, width=w)
    _line_pts(d, [_p(0.24, 0.48, S), _p(0.50, 0.86, S), _p(0.76, 0.48, S)], c, w)
    d.ellipse([0.39 * S, 0.30 * S, 0.61 * S, 0.52 * S], outline=c, width=w)


def _draw_activity(d, c, w, S=512):
    _line_pts(
        d,
        [_p(0.12, 0.52, S), _p(0.30, 0.52, S), _p(0.42, 0.20, S), _p(0.58, 0.80, S), _p(0.70, 0.52, S), _p(0.88, 0.52, S)],
        c,
        w,
    )


_DRAWERS: dict[str, Callable] = {
    "shield": _draw_shield,
    "shield_alert": _draw_shield_alert,
    "layers": _draw_layers,
    "users": _draw_users,
    "wrench": _draw_wrench,
    "check_circle": _draw_check_circle,
    "award": _draw_award,
    "rocket": _draw_rocket,
    "blocks": _draw_blocks,
    "compass": _draw_compass,
    "target": _draw_target,
    "heart": _draw_heart,
    "sparkles": _draw_sparkles,
    "grid": _draw_grid,
    "clock": _draw_clock,
    "refresh": _draw_refresh,
    "eye": _draw_eye,
    "sliders": _draw_sliders,
    "cube": _draw_cube,
    "map_pin": _draw_map_pin,
    "activity": _draw_activity,
}


def available_icons() -> list[str]:
    """Return built-in legacy alias names (official ph/tabler/lucide/icon-park-outline slugs also supported)."""
    return sorted(_DRAWERS.keys())


def _resolve_icon_spec(name: str, library: str = DEFAULT_ICON_LIBRARY) -> tuple[str, str, str]:
    """Return `(prefix, slug, legacy_fallback_key)` from `"prefix:slug"` or bare icon name."""
    raw = name.strip()
    if ":" in raw:
        prefix, slug = raw.split(":", 1)
        prefix, slug = prefix.strip(), slug.strip()
        return prefix, slug, raw
    if library == "ph" and raw in LEGACY_PH_ALIASES:
        return "ph", LEGACY_PH_ALIASES[raw], raw
    return library, raw, raw


def _svg_cache_path(prefix: str, slug: str) -> Path:
    safe_prefix = re.sub(r"[^A-Za-z0-9_-]", "_", prefix)
    safe_slug = re.sub(r"[^A-Za-z0-9_-]", "_", slug)
    return _DISK_CACHE_DIR / f"{safe_prefix}__{safe_slug}.svg"


def _png_cache_path(prefix: str, slug: str, hex_clean: str, size_px: int) -> Path:
    safe_prefix = re.sub(r"[^A-Za-z0-9_-]", "_", prefix)
    safe_slug = re.sub(r"[^A-Za-z0-9_-]", "_", slug)
    return _DISK_CACHE_DIR / f"{safe_prefix}__{safe_slug}__{hex_clean}_{size_px}.png"


def prefetch_icons(names: list[str], library: str = DEFAULT_ICON_LIBRARY) -> dict[str, Path]:
    """
    Batch-fetch missing SVGs via Iconify's official JSON bundle API (`40/chunk`)
    to eliminate HTTP 429 rate-limit errors and populate `resources/icon_cache/`.
    """
    _DISK_CACHE_DIR.mkdir(parents=True, exist_ok=True)
    grouped: dict[str, list[str]] = {}
    resolved_paths: dict[str, Path] = {}

    for raw in names:
        prefix, slug, _ = _resolve_icon_spec(raw, library=library)
        svg_p = _svg_cache_path(prefix, slug)
        resolved_paths[raw] = svg_p
        if not svg_p.exists() or svg_p.stat().st_size < 40:
            grouped.setdefault(prefix, []).append(slug)

    for prefix, slugs in grouped.items():
        unique_slugs = sorted(set(slugs))
        for i in range(0, len(unique_slugs), 40):
            chunk = unique_slugs[i : i + 40]
            url = f"https://api.iconify.design/{prefix}.json?icons={','.join(chunk)}"
            last_err: Exception | None = None
            for attempt in range(4):
                try:
                    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
                    with urllib.request.urlopen(req, timeout=20) as resp:
                        data = json.loads(resp.read().decode("utf-8"))
                    def_w = data.get("width", 256)
                    def_h = data.get("height", 256)
                    icons_map = data.get("icons", {})
                    for slug in chunk:
                        info = icons_map.get(slug)
                        if not info or "body" not in info:
                            raise ValueError(f"Slug '{prefix}:{slug}' not found in Iconify batch response")
                        vw = info.get("width", def_w)
                        vh = info.get("height", def_h)
                        svg_txt = (
                            f'<svg xmlns="http://www.w3.org/2000/svg" '
                            f'width="256" height="256" viewBox="0 0 {vw} {vh}">'
                            f'{info["body"]}</svg>'
                        )
                        _svg_cache_path(prefix, slug).write_text(svg_txt, encoding="utf-8")
                    last_err = None
                    break
                except Exception as exc:
                    last_err = exc
                    time.sleep(1.2 * (attempt + 1))
            if last_err is not None:
                print(
                    f"[icons.py] Warning: Iconify batch fetch failed for {prefix} chunk ({last_err}); "
                    "offline PIL fallback will be used if needed.",
                    file=sys.stderr,
                )
            if i + 40 < len(unique_slugs):
                time.sleep(0.35)

    return resolved_paths


def _render_pil_fallback(legacy_key: str, color_hex: str, size_px: int, stroke_px: int) -> bytes:
    S = 512
    img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    col = _hex_rgba(color_hex, 255)
    fn = _DRAWERS.get(legacy_key, _draw_sparkles)
    fn(draw, col, stroke_px, S)
    out_im = img.resize((size_px, size_px), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    out_im.save(buf, format="PNG", optimize=True)
    return buf.getvalue()


def render_icon_png(
    name: str,
    color_hex: str = "#2C9FD9",
    size_px: int = 256,
    stroke_px: int = 34,
    library: str = DEFAULT_ICON_LIBRARY,
) -> bytes:
    """Render an anti-aliased RGBA PNG icon via Iconify + resvg_py (with cached PIL fallback)."""
    prefix, slug, legacy_key = _resolve_icon_spec(name, library=library)
    hex_clean = color_hex.strip().lstrip("#").upper()
    mem_key = (prefix, slug, hex_clean, size_px)
    if mem_key in _ICON_CACHE:
        return _ICON_CACHE[mem_key]

    png_p = _png_cache_path(prefix, slug, hex_clean, size_px)
    if png_p.exists() and png_p.stat().st_size > 100:
        data = png_p.read_bytes()
        _ICON_CACHE[mem_key] = data
        return data

    if resvg_py is not None:
        svg_p = _svg_cache_path(prefix, slug)
        if not svg_p.exists() or svg_p.stat().st_size < 40:
            prefetch_icons([f"{prefix}:{slug}"], library=prefix)
        if svg_p.exists() and svg_p.stat().st_size >= 40:
            try:
                svg_txt = svg_p.read_text(encoding="utf-8")
                hex_tag = f"#{hex_clean}"
                colored = re.sub(r"currentColor", hex_tag, svg_txt, flags=re.IGNORECASE)
                colored = re.sub(
                    r'(stroke|fill)="(?:#000000|#000|black)"',
                    rf'\1="{hex_tag}"',
                    colored,
                    flags=re.IGNORECASE,
                )
                data = resvg_py.svg_to_bytes(svg_string=colored, width=size_px, height=size_px)
                _DISK_CACHE_DIR.mkdir(parents=True, exist_ok=True)
                png_p.write_bytes(data)
                _ICON_CACHE[mem_key] = data
                return data
            except Exception as exc:
                print(f"[icons.py] Warning: resvg render failed for {prefix}:{slug} ({exc}); falling back to PIL.", file=sys.stderr)

    data = _render_pil_fallback(legacy_key, color_hex, size_px, stroke_px)
    _ICON_CACHE[mem_key] = data
    return data


def add_icon(
    slide,
    icon_name: str,
    left_in: float,
    top_in: float,
    size_in: float,
    color_hex: str = "#2C9FD9",
    name: str = "deco_icon",
    library: str = DEFAULT_ICON_LIBRARY,
):
    """Insert a crisp transparent vector-rendered PNG icon at exact coordinates."""
    png = render_icon_png(icon_name, color_hex=color_hex, library=library)
    pic = slide.shapes.add_picture(
        io.BytesIO(png), Inches(left_in), Inches(top_in), Inches(size_in), Inches(size_in)
    )
    pic.name = name
    return pic


def add_icon_badge(
    slide,
    icon_name: str,
    left_in: float,
    top_in: float,
    diameter_in: float,
    bg_hex: str | None = "#2C9FD9",
    icon_hex: str = "#FFFFFF",
    ring_hex: str | None = None,
    ring_pt: float = 1.5,
    name_prefix: str = "deco_badge",
    library: str = DEFAULT_ICON_LIBRARY,
):
    """Insert a circular icon badge (filled circle or outline ring + centered vector icon)."""
    add_rect(
        slide,
        left_in,
        top_in,
        diameter_in,
        diameter_in,
        fill_hex=bg_hex,
        line_hex=ring_hex,
        line_pt=ring_pt,
        oval=True,
        name=f"{name_prefix}_circle",
    )
    ico_sz = diameter_in * 0.56
    pad = (diameter_in - ico_sz) / 2.0
    return add_icon(
        slide,
        icon_name,
        left_in + pad,
        top_in + pad,
        ico_sz,
        color_hex=icon_hex,
        name=f"{name_prefix}_ico",
        library=library,
    )
