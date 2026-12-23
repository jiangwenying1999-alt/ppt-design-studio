#!/usr/bin/env python3
"""Style Token loader, schema validator, and PPTX style extractor."""

from __future__ import annotations

import argparse
from collections import Counter
import copy
import json
import os
from pathlib import Path
import re
import sys

from pptx import Presentation
from pptx.oxml.ns import qn

STYLES_DIR = Path(__file__).resolve().parent.parent / "resources" / "styles"
HEX_RE = re.compile(r"^#[0-9A-Fa-f]{6}$")
CJK_RE = re.compile(r"[\u4e00-\u9fff\u3400-\u4dbf\uf900-\ufaff]")
LATIN_RE = re.compile(r"[A-Za-z0-9]")

REQUIRED_PALETTE_KEYS = (
    "bg_canvas",
    "bg_surface",
    "bg_surface_alt",
    "brand_primary",
    "brand_secondary",
    "accent",
    "text_primary",
    "text_secondary",
    "text_muted",
    "text_on_brand",
    "divider",
    "chart_series",
)
REQUIRED_SCALE_KEYS = (
    "cover_title",
    "slide_title",
    "section_kicker",
    "card_title",
    "body",
    "caption",
    "kpi_number",
)
REQUIRED_HEADING_LEVELS = ("h1", "h2", "h3", "h4", "h5", "note")


def list_styles() -> list[str]:
    """Return sorted IDs of all built-in preset styles."""
    if not STYLES_DIR.exists():
        return []
    return sorted(p.stem for p in STYLES_DIR.glob("*.json"))


def load_style(name_or_path: str) -> dict:
    """Load a style token JSON by preset id or file path."""
    candidate = Path(name_or_path)
    if not candidate.exists():
        stem = name_or_path[:-5] if name_or_path.endswith(".json") else name_or_path
        candidate = STYLES_DIR / f"{stem}.json"
    if not candidate.exists():
        raise FileNotFoundError(
            f"Style '{name_or_path}' not found. Available presets: {list_styles()}"
        )
    with candidate.open("r", encoding="utf-8") as fh:
        data = json.load(fh)
    errors = validate_style(data)
    if errors:
        raise ValueError(f"Invalid style token '{candidate}': " + "; ".join(errors))
    return data


def validate_style(style: dict) -> list[str]:
    """Validate a style token dictionary against the v1.2 schema."""
    errors: list[str] = []
    if not isinstance(style, dict):
        return ["Root style object must be a JSON object"]

    for key in ("id", "name", "canvas", "grid", "palette", "typography", "chrome"):
        if key not in style:
            errors.append(f"Missing top-level key '{key}'")
    if errors:
        return errors

    canvas = style["canvas"]
    for ck in ("width_in", "height_in", "aspect"):
        if ck not in canvas:
            errors.append(f"Missing canvas.{ck}")
    if isinstance(canvas.get("width_in"), (int, float)) and canvas["width_in"] <= 0:
        errors.append("canvas.width_in must be > 0")
    if isinstance(canvas.get("height_in"), (int, float)) and canvas["height_in"] <= 0:
        errors.append("canvas.height_in must be > 0")

    grid = style["grid"]
    for gk in (
        "margin_left",
        "margin_right",
        "margin_top",
        "margin_bottom",
        "columns",
        "gutter",
        "logo_box",
        "title_top",
        "content_top",
        "footer_top",
    ):
        if gk not in grid:
            errors.append(f"Missing grid.{gk}")
    logo_box = grid.get("logo_box", {})
    for lk in ("left", "top", "height"):
        if lk not in logo_box:
            errors.append(f"Missing grid.logo_box.{lk}")

    pal = style["palette"]
    for pk in REQUIRED_PALETTE_KEYS:
        if pk not in pal:
            errors.append(f"Missing palette.{pk}")
        elif pk == "chart_series":
            if not isinstance(pal[pk], list) or len(pal[pk]) < 3:
                errors.append("palette.chart_series must have >= 3 hex colors")
            elif any(not isinstance(c, str) or not HEX_RE.match(c) for c in pal[pk]):
                errors.append("palette.chart_series contains invalid hex color")
        elif not isinstance(pal[pk], str) or not HEX_RE.match(pal[pk]):
            errors.append(f"palette.{pk} must be #RRGGBB")

    typo = style["typography"]
    for tk in ("latin_font", "cjk_font", "fallback_latin", "fallback_cjk", "scale", "bilingual_rules"):
        if tk not in typo:
            errors.append(f"Missing typography.{tk}")
    scale = typo.get("scale", {})
    for sk in REQUIRED_SCALE_KEYS:
        entry = scale.get(sk)
        if not isinstance(entry, dict) or "en" not in entry or "zh" not in entry:
            errors.append(f"typography.scale.{sk} must specify 'en' and 'zh' pt sizes")

    if "headings" in typo:
        headings = typo["headings"]
        if not isinstance(headings, dict):
            errors.append("typography.headings must be a JSON object")
        else:
            for lvl in REQUIRED_HEADING_LEVELS:
                h_entry = headings.get(lvl)
                if not isinstance(h_entry, dict):
                    errors.append(f"Missing typography.headings.{lvl}")
                    continue
                for fk in ("en", "zh", "zh_only"):
                    val = h_entry.get(fk)
                    if not isinstance(val, (int, float)) or isinstance(val, bool) or val <= 0:
                        errors.append(f"typography.headings.{lvl}.{fk} must be a positive number")

    br = typo.get("bilingual_rules", {})
    for bk in ("merge_single_box", "line_spacing", "secondary_space_before_pt", "primary_bold_body", "max_en_body_width_in"):
        if bk not in br:
            errors.append(f"Missing typography.bilingual_rules.{bk}")

    chrome = style["chrome"]
    for chk in (
        "card_radius_adj",
        "show_slide_number",
        "strip_decorative_stars",
        "strip_redundant_index_prefix",
        "header_running_label",
        "clip_ambient_layers_to_canvas",
    ):
        if chk not in chrome:
            errors.append(f"Missing chrome.{chk}")

    return errors


def _rgb_to_hex(rgb) -> str | None:
    if rgb is None:
        return None
    try:
        return f"#{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"
    except Exception:
        s = str(rgb)
        if re.match(r"^[0-9A-Fa-f]{6}$", s):
            return "#" + s.upper()
        return None


def _luminance(hex_color: str) -> float:
    r = int(hex_color[1:3], 16) / 255.0
    g = int(hex_color[3:5], 16) / 255.0
    b = int(hex_color[5:7], 16) / 255.0
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def _saturation(hex_color: str) -> float:
    r = int(hex_color[1:3], 16) / 255.0
    g = int(hex_color[3:5], 16) / 255.0
    b = int(hex_color[5:7], 16) / 255.0
    mx, mn = max(r, g, b), min(r, g, b)
    return 0.0 if mx == 0 else (mx - mn) / mx


def _darken(hex_color: str, factor: float = 0.75) -> str:
    r = max(0, min(255, int(int(hex_color[1:3], 16) * factor)))
    g = max(0, min(255, int(int(hex_color[3:5], 16) * factor)))
    b = max(0, min(255, int(int(hex_color[5:7], 16) * factor)))
    return f"#{r:02X}{g:02X}{b:02X}"


def _lighten(hex_color: str, mix: float = 0.35) -> str:
    r = int(int(hex_color[1:3], 16) + (255 - int(hex_color[1:3], 16)) * mix)
    g = int(int(hex_color[3:5], 16) + (255 - int(hex_color[3:5], 16)) * mix)
    b = int(int(hex_color[5:7], 16) + (255 - int(hex_color[5:7], 16)) * mix)
    return f"#{min(255, r):02X}{min(255, g):02X}{min(255, b):02X}"


def _iter_shapes_recursive(shapes):
    for sh in shapes:
        yield sh
        if sh.shape_type == 6:
            yield from _iter_shapes_recursive(sh.shapes)


def extract_style_from_pptx(
    pptx_path: str,
    style_id: str | None = None,
    style_name: str | None = None,
) -> dict:
    """Extract a validated Style Token dict from an existing .pptx presentation."""
    prs = Presentation(pptx_path)
    base = load_style("swiss-light-blue")
    out = copy.deepcopy(base)

    src_stem = Path(pptx_path).stem
    out["id"] = re.sub(r"[^a-zA-Z0-9_-]+", "-", (style_id or src_stem)).strip("-").lower() or "extracted-style"
    out["name"] = style_name or f"Extracted Style ({src_stem})"
    out["canvas"] = {
        "width_in": round(prs.slide_width.inches, 3),
        "height_in": round(prs.slide_height.inches, 3),
        "aspect": "16:9" if abs(prs.slide_width.inches / prs.slide_height.inches - 16 / 9) < 0.05 else "custom",
    }

    bg_counter: Counter[str] = Counter()
    accent_counter: Counter[str] = Counter()
    text_counter: Counter[str] = Counter()
    surface_counter: Counter[str] = Counter()
    latin_counter: Counter[str] = Counter()
    cjk_counter: Counter[str] = Counter()
    title_sizes_en: list[float] = []
    title_sizes_zh: list[float] = []
    body_sizes_en: list[float] = []
    body_sizes_zh: list[float] = []
    left_margins: list[float] = []

    for slide in prs.slides:
        try:
            fill = slide.background.fill
            if fill.type == 1:
                hx = _rgb_to_hex(fill.fore_color.rgb)
                if hx:
                    bg_counter[hx] += 1
        except Exception:
            pass

        for sh in _iter_shapes_recursive(slide.shapes):
            if 0.35 <= sh.left.inches <= 1.2 and sh.top.inches >= 0.6:
                left_margins.append(round(sh.left.inches, 2))
            try:
                if sh.shape_type in (1, 5) and sh.fill.type == 1:
                    hx = _rgb_to_hex(sh.fill.fore_color.rgb)
                    if hx:
                        if _saturation(hx) >= 0.28 and 0.12 < _luminance(hx) < 0.88:
                            accent_counter[hx] += 1
                        elif _luminance(hx) > 0.86 or _luminance(hx) < 0.18:
                            surface_counter[hx] += 1
            except Exception:
                pass

            if not sh.has_text_frame:
                continue
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    txt = r.text.strip()
                    if not txt:
                        continue
                    rPr = r._r.find(qn("a:rPr"))
                    lat = None
                    ea = None
                    if rPr is not None:
                        lat_el = rPr.find(qn("a:latin"))
                        ea_el = rPr.find(qn("a:ea"))
                        lat = lat_el.get("typeface") if lat_el is not None else None
                        ea = ea_el.get("typeface") if ea_el is not None else None
                    if not lat and r.font.name:
                        lat = r.font.name
                    if CJK_RE.search(txt):
                        font_zh = ea or lat
                        if font_zh and font_zh not in ("宋体", "SimSun"):
                            cjk_counter[font_zh] += len(txt)
                        if r.font.size:
                            pt = r.font.size.pt
                            if pt >= 13.0:
                                title_sizes_zh.append(pt)
                            elif 7.5 <= pt <= 12.5:
                                body_sizes_zh.append(pt)
                    elif LATIN_RE.search(txt):
                        if lat and lat not in ("宋体", "SimSun"):
                            latin_counter[lat] += len(txt)
                        if r.font.size:
                            pt = r.font.size.pt
                            if pt >= 18.0:
                                title_sizes_en.append(pt)
                            elif 8.5 <= pt <= 14.5:
                                body_sizes_en.append(pt)
                    try:
                        if r.font.color and r.font.color.type == 1:
                            hx = _rgb_to_hex(r.font.color.rgb)
                            if hx:
                                if _saturation(hx) >= 0.30:
                                    accent_counter[hx] += 1
                                else:
                                    text_counter[hx] += 1
                    except Exception:
                        pass

    bg_canvas = bg_counter.most_common(1)[0][0] if bg_counter else base["palette"]["bg_canvas"]
    is_dark = _luminance(bg_canvas) < 0.35
    brand_primary = accent_counter.most_common(1)[0][0] if accent_counter else base["palette"]["brand_primary"]
    brand_secondary = (
        accent_counter.most_common(2)[1][0]
        if len(accent_counter) >= 2
        else _darken(brand_primary, 0.72)
    )
    accent = _lighten(brand_primary, 0.25)

    out["palette"]["bg_canvas"] = bg_canvas
    out["palette"]["brand_primary"] = brand_primary
    out["palette"]["brand_secondary"] = brand_secondary
    out["palette"]["accent"] = accent
    out["palette"]["chart_series"] = [
        brand_primary,
        brand_secondary,
        accent,
        _darken(brand_secondary, 0.8),
        "#94A3B8",
    ]
    if is_dark:
        out["palette"]["bg_surface"] = "#131C31"
        out["palette"]["bg_surface_alt"] = "#1E293B"
        out["palette"]["text_primary"] = "#F8FAFC"
        out["palette"]["text_secondary"] = "#94A3B8"
        out["palette"]["text_muted"] = "#64748B"
        out["palette"]["text_on_brand"] = "#0B1120"
        out["palette"]["divider"] = "#26334D"
    else:
        non_white_surfs = [c for c, _ in surface_counter.most_common(5) if c.upper() != bg_canvas.upper()]
        if non_white_surfs:
            out["palette"]["bg_surface"] = non_white_surfs[0]
        if len(non_white_surfs) >= 2:
            out["palette"]["bg_surface_alt"] = non_white_surfs[1]
        dark_texts = [c for c, _ in text_counter.most_common(8) if _luminance(c) < 0.25]
        mid_texts = [c for c, _ in text_counter.most_common(8) if 0.25 <= _luminance(c) < 0.60]
        if dark_texts:
            out["palette"]["text_primary"] = dark_texts[0]
        if mid_texts:
            out["palette"]["text_secondary"] = mid_texts[0]

    if latin_counter:
        out["typography"]["latin_font"] = latin_counter.most_common(1)[0][0]
    if cjk_counter:
        out["typography"]["cjk_font"] = cjk_counter.most_common(1)[0][0]

    if left_margins:
        mode_margin = Counter(left_margins).most_common(1)[0][0]
        out["grid"]["margin_left"] = mode_margin
        out["grid"]["margin_right"] = mode_margin

    if title_sizes_en:
        modal_en_title = round(Counter(title_sizes_en).most_common(1)[0][0], 1)
        out["typography"]["scale"]["slide_title"]["en"] = modal_en_title
        if "headings" in out["typography"] and "h2" in out["typography"]["headings"]:
            out["typography"]["headings"]["h2"]["en"] = modal_en_title
    if title_sizes_zh:
        modal_zh_title = round(Counter(title_sizes_zh).most_common(1)[0][0], 1)
        out["typography"]["scale"]["slide_title"]["zh"] = modal_zh_title
        if "headings" in out["typography"] and "h2" in out["typography"]["headings"]:
            if title_sizes_en:
                out["typography"]["headings"]["h2"]["zh"] = modal_zh_title
            else:
                out["typography"]["headings"]["h2"]["zh_only"] = modal_zh_title
    if body_sizes_en:
        out["typography"]["scale"]["body"]["en"] = round(Counter(body_sizes_en).most_common(1)[0][0], 1)
    if body_sizes_zh:
        out["typography"]["scale"]["body"]["zh"] = round(Counter(body_sizes_zh).most_common(1)[0][0], 1)

    return out


def main() -> int:
    parser = argparse.ArgumentParser(description="PPT Design Studio Style Token utility")
    sub = parser.add_subparsers(dest="cmd", required=True)

    sub.add_parser("list", help="List built-in preset style IDs")

    p_val = sub.add_parser("validate", help="Validate a Style Token JSON file or preset ID")
    p_val.add_argument("target", help="Preset ID or path to .json file")

    p_ext = sub.add_parser("extract", help="Extract a Style Token JSON from a reference .pptx")
    p_ext.add_argument("pptx", help="Reference .pptx file path")
    p_ext.add_argument("--out", required=True, help="Output .json file path")
    p_ext.add_argument("--id", default=None, help="Override extracted style id")
    p_ext.add_argument("--name", default=None, help="Override extracted style display name")

    args = parser.parse_args()
    if args.cmd == "list":
        for sid in list_styles():
            print(sid)
        return 0

    if args.cmd == "validate":
        try:
            data = load_style(args.target)
        except Exception as exc:
            print(f"INVALID: {exc}", file=sys.stderr)
            return 1
        print(f"VALID: {data['id']} ({data['name']})")
        return 0

    if args.cmd == "extract":
        extracted = extract_style_from_pptx(args.pptx, args.id, args.name)
        errors = validate_style(extracted)
        if errors:
            print("EXTRACTION INVALID: " + "; ".join(errors), file=sys.stderr)
            return 1
        out_path = Path(args.out)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        with out_path.open("w", encoding="utf-8") as fh:
            json.dump(extracted, fh, ensure_ascii=False, indent=2)
        print(f"EXTRACTED: {extracted['id']} -> {out_path}")
        return 0

    return 1


if __name__ == "__main__":
    raise SystemExit(main())
