#!/usr/bin/env python3
"""Core PPTX construction, bilingual typography, image fitting, and copy-fidelity primitives."""

from __future__ import annotations

import copy
import hashlib
import io
import json
import os
from pathlib import Path
import re
from typing import Iterable

from PIL import Image, ImageDraw, ImageFont, ImageOps
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

CJK_RE = re.compile(r"[\u4e00-\u9fff\u3400-\u4dbf\uf900-\ufaff]")
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"

DEFAULT_HEADINGS: dict[str, dict] = {
    "h1": {"en": 38.0, "zh": 20.0, "zh_only": 34.0, "bold": True, "role": "Cover / Section Divider Title"},
    "h2": {"en": 26.0, "zh": 10.0, "zh_only": 24.0, "bold": True, "role": "Content Slide Main Title (title_main, strict 0-drift)"},
    "h3": {"en": 19.0, "zh": 10.5, "zh_only": 18.0, "bold": True, "role": "Core Module / Zone Heading"},
    "h4": {"en": 14.5, "zh": 8.5, "zh_only": 14.0, "bold": True, "role": "Card Title / Lead Heading"},
    "h5": {"en": 9.5, "zh": 7.5, "zh_only": 10.5, "bold": True, "role": "List Item / Bullet Heading / Kicker"},
    "note": {"en": 7.0, "zh": 6.5, "zh_only": 7.5, "bold": False, "role": "Annotation / Footnote / Data Source / Footer"},
}


def hex_to_rgb(hex_str: str) -> RGBColor:
    s = hex_str.strip().lstrip("#")
    return RGBColor(int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))


def set_rpr_dual_font(rPr, latin_font: str, ea_font: str) -> None:
    """Explicitly set <a:latin>, <a:ea>, and <a:cs> on any rPr/defRPr/endParaRPr element."""
    if rPr is None:
        return
    for tag in ("a:latin", "a:ea", "a:cs"):
        for el in list(rPr.findall(qn(tag))):
            rPr.remove(el)
    rPr.append(parse_xml(f'<a:latin xmlns:a="{A_NS}" typeface="{latin_font}"/>'))
    rPr.append(parse_xml(f'<a:ea xmlns:a="{A_NS}" typeface="{ea_font}"/>'))
    rPr.append(parse_xml(f'<a:cs xmlns:a="{A_NS}" typeface="{latin_font}"/>'))


def apply_dual_font(run, latin_font: str, ea_font: str) -> None:
    """Set explicit Latin and CJK fonts on a python-pptx text run."""
    run.font.name = latin_font
    rPr = run._r.get_or_add_rPr()
    set_rpr_dual_font(rPr, latin_font, ea_font)


def _apply_dual_font_to_textframe(tf, latin_font: str, ea_font: str) -> None:
    for p in tf.paragraphs:
        pPr = p._p.pPr
        if pPr is not None:
            defRPr = pPr.find(qn("a:defRPr"))
            if defRPr is not None:
                set_rpr_dual_font(defRPr, latin_font, ea_font)
        endParaRPr = p._p.find(qn("a:endParaRPr"))
        if endParaRPr is not None:
            set_rpr_dual_font(endParaRPr, latin_font, ea_font)
        runs = list(p.runs)
        for r in runs:
            apply_dual_font(r, latin_font, ea_font)


def _iter_shapes_recursive(shapes):
    for sh in shapes:
        yield sh
        if sh.shape_type == 6:
            yield from _iter_shapes_recursive(sh.shapes)


def enforce_dual_fonts_all_slides(prs: Presentation, style: dict) -> None:
    """Enforce explicit dual-script fonts across every slide, group, and table."""
    latin_font = style["typography"]["latin_font"]
    ea_font = style["typography"]["cjk_font"]
    for slide in prs.slides:
        for sh in _iter_shapes_recursive(slide.shapes):
            if sh.has_text_frame:
                _apply_dual_font_to_textframe(sh.text_frame, latin_font, ea_font)
            if sh.has_table:
                for row in sh.table.rows:
                    for cell in row.cells:
                        _apply_dual_font_to_textframe(cell.text_frame, latin_font, ea_font)


def set_slide_background(slide, hex_color: str) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = hex_to_rgb(hex_color)


def _strip_effects(sh) -> None:
    spPr = sh._element.spPr
    for eff in list(spPr.findall(qn("a:effectLst"))):
        spPr.remove(eff)
    spPr.append(parse_xml(f'<a:effectLst xmlns:a="{A_NS}"/>'))
    style_el = sh._element.find(qn("p:style"))
    if style_el is not None:
        eff_ref = style_el.find(qn("a:effectRef"))
        if eff_ref is not None:
            eff_ref.set("idx", "0")


def add_rect(
    slide,
    left_in: float,
    top_in: float,
    w_in: float,
    h_in: float,
    fill_hex: str | None = None,
    line_hex: str | None = None,
    line_pt: float = 0.75,
    radius_adj: float | None = None,
    oval: bool = False,
    name: str = "deco_rect",
):
    """Add a crisp flat AutoShape rectangle, rounded rectangle, or oval without default drop shadow."""
    if oval:
        shape_type = MSO_SHAPE.OVAL
    elif radius_adj is not None and radius_adj > 0:
        shape_type = MSO_SHAPE.ROUNDED_RECTANGLE
    else:
        shape_type = MSO_SHAPE.RECTANGLE

    sh = slide.shapes.add_shape(
        shape_type,
        Inches(left_in),
        Inches(top_in),
        Inches(max(w_in, 0.01)),
        Inches(max(h_in, 0.01)),
    )
    sh.name = name
    if radius_adj is not None and not oval and radius_adj > 0 and len(sh.adjustments) > 0:
        sh.adjustments[0] = radius_adj

    if fill_hex:
        sh.fill.solid()
        sh.fill.fore_color.rgb = hex_to_rgb(fill_hex)
    else:
        sh.fill.background()

    if line_hex:
        sh.line.color.rgb = hex_to_rgb(line_hex)
        sh.line.width = Pt(line_pt)
    else:
        sh.line.fill.background()

    _strip_effects(sh)
    return sh


def add_textbox_runs(
    slide,
    left_in: float,
    top_in: float,
    w_in: float,
    h_in: float,
    lines_spec: list[dict],
    style: dict,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    v_anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
    word_wrap: bool = True,
    name: str = "body_box",
):
    """Create a textbox from explicit paragraph/run specs with dual-script OOXML fonts."""
    latin_font = style["typography"]["latin_font"]
    ea_font = style["typography"]["cjk_font"]
    tb = slide.shapes.add_textbox(
        Inches(left_in), Inches(top_in), Inches(max(w_in, 0.1)), Inches(max(h_in, 0.1))
    )
    tb.name = name
    tf = tb.text_frame
    tf.word_wrap = word_wrap
    tf.vertical_anchor = v_anchor
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0

    for idx, spec in enumerate(lines_spec):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = spec.get("align", align)
        p.line_spacing = spec.get("line_spacing", style["typography"]["bilingual_rules"]["line_spacing"])
        sb = spec.get("space_before", 0.0)
        p.space_before = Pt(sb) if sb else Pt(0)
        p.space_after = Pt(spec.get("space_after", 0.0))

        for run_tuple in spec["runs"]:
            txt, sz, bd, color_hex = run_tuple
            r = p.add_run()
            r.text = txt
            r.font.size = Pt(sz)
            r.font.bold = bd
            r.font.color.rgb = hex_to_rgb(color_hex)
            apply_dual_font(r, latin_font, ea_font)

        # Ensure endParaRPr also carries dual fonts cleanly
        endParaRPr = p._p.find(qn("a:endParaRPr"))
        if endParaRPr is not None:
            set_rpr_dual_font(endParaRPr, latin_font, ea_font)

    return tb


def add_styled_textbox(
    slide,
    left_in: float,
    top_in: float,
    w_in: float,
    h_in: float,
    blocks: list[dict],
    style: dict,
    lang_mode: str = "zh",
    role: str = "body",
    align: PP_ALIGN = PP_ALIGN.LEFT,
    v_anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
    word_wrap: bool = True,
    name: str = "body_block",
    on_brand: bool = False,
):
    """
    Adaptive 4-language textbox builder (`zh`, `en`, `en-zh`, `zh-en`).
    Each block dict accepts:
      { "primary": str, "secondary": str|None, "role": str|None, "bold": bool|None,
        "color": hex|None, "secondary_color": hex|None, "space_before": float|None }
    In bilingual modes, merges primary + secondary into ONE textbox with single line spacing (1.0).
    """
    pal = style["palette"]
    scale = style["typography"]["scale"]
    br = style["typography"]["bilingual_rules"]
    ls = br.get("line_spacing", 1.0)
    sec_sb = br.get("secondary_space_before_pt", 3.0)

    is_en_primary = lang_mode.startswith("en")
    mono_zh_scale = {
        "cover_title": 32,
        "slide_title": 24,
        "section_kicker": 10.5,
        "card_title": 15,
        "body": 11.5,
        "caption": 9.5,
        "kpi_number": 34,
    }
    lines_spec: list[dict] = []

    for b_idx, blk in enumerate(blocks):
        b_role = blk.get("role", role)
        sc = scale.get(b_role, scale["body"])
        if blk.get("size"):
            pri_sz = blk["size"]
        elif lang_mode == "zh":
            pri_sz = mono_zh_scale.get(b_role, max(sc["zh"], 11.0))
        else:
            pri_sz = sc["en"] if is_en_primary else sc["zh"]
        sec_sz = blk.get("secondary_size") or (sc["zh"] if is_en_primary else sc["en"])

        default_pri_color = pal["text_on_brand"] if on_brand else pal["text_primary"]
        default_sec_color = pal["text_on_brand"] if on_brand else pal["text_secondary"]
        pri_color = blk.get("color", default_pri_color)
        sec_color = blk.get("secondary_color", default_sec_color)

        default_pri_bold = (
            True
            if b_role in ("cover_title", "slide_title", "card_title", "kpi_number", "section_kicker")
            else (br.get("primary_bold_body", True) if lang_mode == "en-zh" else False)
        )
        pri_bold = blk.get("bold", default_pri_bold)
        sec_bold = blk.get("secondary_bold", False)

        pri_text = (blk.get("primary") or "").strip()
        sec_text = (blk.get("secondary") or "").strip() if blk.get("secondary") else ""

        if pri_text:
            lines_spec.append(
                {
                    "runs": [(pri_text, pri_sz, pri_bold, pri_color)],
                    "line_spacing": ls,
                    "space_before": blk.get("space_before", 5.0 if b_idx > 0 else 0.0),
                    "align": blk.get("align", align),
                }
            )
        if sec_text and lang_mode in ("en-zh", "zh-en"):
            lines_spec.append(
                {
                    "runs": [(sec_text, sec_sz, sec_bold, sec_color)],
                    "line_spacing": ls,
                    "space_before": blk.get("secondary_space_before", sec_sb if pri_text else 0.0),
                    "align": blk.get("align", align),
                }
            )

    if not lines_spec:
        lines_spec = [{"runs": [(" ", scale["body"]["zh"], False, pal["text_primary"])], "line_spacing": ls}]

    return add_textbox_runs(
        slide,
        left_in,
        top_in,
        w_in,
        h_in,
        lines_spec,
        style,
        align=align,
        v_anchor=v_anchor,
        word_wrap=word_wrap,
        name=name,
    )


def get_heading_spec(style: dict, level: str, lang_mode: str = "en-zh") -> dict:
    """Resolve standardized H1-H5 or note font sizes and bold flags from style.typography.headings."""
    lvl = level.strip().lower()
    if lvl not in DEFAULT_HEADINGS:
        raise ValueError(f"Unknown heading level '{level}'. Expected one of {tuple(DEFAULT_HEADINGS.keys())}")
    headings_cfg = style.get("typography", {}).get("headings", {})
    spec = headings_cfg.get(lvl, DEFAULT_HEADINGS[lvl])

    if lang_mode == "zh":
        primary_pt = float(spec["zh_only"])
        secondary_pt = None
    elif lang_mode == "en":
        primary_pt = float(spec["en"])
        secondary_pt = None
    elif lang_mode == "en-zh":
        primary_pt = float(spec["en"])
        secondary_pt = float(spec["zh"])
    elif lang_mode == "zh-en":
        primary_pt = float(spec["zh_only"])
        secondary_pt = float(spec["zh"])
    else:
        raise ValueError(f"Unsupported lang_mode '{lang_mode}'")

    return {
        "level": lvl,
        "primary_pt": primary_pt,
        "secondary_pt": secondary_pt,
        "bold": bool(spec.get("bold", lvl != "note")),
        "secondary_bold": (lvl == "h2"),
    }


def add_heading_box(
    slide,
    style: dict,
    level: str,
    left_in: float,
    top_in: float,
    w_in: float,
    h_in: float,
    primary_text: str,
    secondary_text: str | None = None,
    lang_mode: str = "en-zh",
    color_hex: str | None = None,
    secondary_color_hex: str | None = None,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    v_anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
    space_before_sec: float | None = None,
    bold: bool | None = None,
    secondary_bold: bool | None = None,
    name: str | None = None,
    on_brand: bool = False,
):
    """Create a textbox locked to the style's H1-H5 or note tier with dual-script OOXML fonts."""
    spec = get_heading_spec(style, level, lang_mode=lang_mode)
    lvl = spec["level"]
    pal = style["palette"]
    br = style["typography"]["bilingual_rules"]
    ls = br.get("line_spacing", 1.0)
    sb_sec = br.get("secondary_space_before_pt", 3.0) if space_before_sec is None else space_before_sec

    if name is None:
        if lvl == "h2":
            box_name = "title_main"
        elif lvl == "note":
            box_name = "note_text"
        else:
            box_name = f"title_{lvl}"
    else:
        box_name = name

    if color_hex is None:
        pri_color = pal["text_on_brand"] if on_brand else (pal["text_muted"] if lvl == "note" else pal["text_primary"])
    else:
        pri_color = color_hex

    if secondary_color_hex is None:
        sec_color = pal["text_on_brand"] if on_brand else (pal["brand_primary"] if lvl == "h2" else pal["text_secondary"])
    else:
        sec_color = secondary_color_hex

    pri_bold = spec["bold"] if bold is None else bold
    sec_bold = spec["secondary_bold"] if secondary_bold is None else secondary_bold

    lines_spec: list[dict] = [
        {
            "runs": [(primary_text, spec["primary_pt"], pri_bold, pri_color)],
            "line_spacing": ls,
            "align": align,
        }
    ]
    if secondary_text and lang_mode in ("en-zh", "zh-en") and spec["secondary_pt"] is not None:
        lines_spec.append(
            {
                "runs": [(secondary_text, spec["secondary_pt"], sec_bold, sec_color)],
                "line_spacing": ls,
                "space_before": sb_sec,
                "align": align,
            }
        )

    return add_textbox_runs(
        slide,
        left_in,
        top_in,
        w_in,
        h_in,
        lines_spec,
        style,
        align=align,
        v_anchor=v_anchor,
        word_wrap=True,
        name=box_name,
    )


def crop_image_to_ratio(
    blob_or_path: bytes | str | Path,
    target_w_in: float,
    target_h_in: float,
    dpi: int = 220,
    centering: tuple[float, float] = (0.5, 0.5),
) -> io.BytesIO:
    """Aspect-fit and center-crop image without stretching distortion."""
    if isinstance(blob_or_path, (str, Path)):
        im = Image.open(blob_or_path)
    else:
        im = Image.open(io.BytesIO(blob_or_path))

    if im.mode in ("RGBA", "P", "LA"):
        bg = Image.new("RGB", im.size, (255, 255, 255))
        if im.mode == "P":
            im = im.convert("RGBA")
        bg.paste(im, mask=im.split()[-1] if "A" in im.mode else None)
        im = bg
    elif im.mode != "RGB":
        im = im.convert("RGB")

    tw = max(int(round(target_w_in * dpi)), 120)
    th = max(int(round(target_h_in * dpi)), 120)
    cropped = ImageOps.fit(im, (tw, th), method=Image.Resampling.LANCZOS, centering=centering)
    out = io.BytesIO()
    cropped.save(out, format="JPEG", quality=93, optimize=True)
    out.seek(0)
    return out


def add_fitted_picture(
    slide,
    blob_or_path: bytes | str | Path,
    left_in: float,
    top_in: float,
    w_in: float,
    h_in: float,
    dpi: int = 220,
    centering: tuple[float, float] = (0.5, 0.5),
    name: str = "photo_item",
    preserve_alpha: bool = False,
):
    """Insert an aspect-cropped image (or alpha-preserving PNG when requested)."""
    if preserve_alpha:
        stream = open(blob_or_path, "rb") if isinstance(blob_or_path, (str, Path)) else io.BytesIO(blob_or_path)
        pic = slide.shapes.add_picture(stream, Inches(left_in), Inches(top_in), Inches(w_in), Inches(h_in))
        if isinstance(blob_or_path, (str, Path)):
            stream.close()
        pic.name = name
        return pic

    stream = crop_image_to_ratio(blob_or_path, w_in, h_in, dpi=dpi, centering=centering)
    pic = slide.shapes.add_picture(stream, Inches(left_in), Inches(top_in), Inches(w_in), Inches(h_in))
    pic.name = name
    return pic


def clip_ambient_pictures_to_canvas(
    prs: Presentation,
    name_prefixes: tuple[str, ...] = ("Glow", "ambient_", "deco_glow"),
) -> int:
    """Crop protruding ambient RGBA PNG layers strictly inside the slide canvas, preserving Z-order."""
    sw = prs.slide_width.inches
    sh_h = prs.slide_height.inches
    cache: dict[tuple, bytes] = {}
    cropped_count = 0

    for slide in prs.slides:
        for sh in list(slide.shapes):
            if int(sh.shape_type) != 13:
                continue
            if not any(sh.name.startswith(pfx) or sh.name == pfx for pfx in name_prefixes):
                continue

            l = sh.left.inches
            t = sh.top.inches
            w = sh.width.inches
            h = sh.height.inches
            r = l + w
            b = t + h
            if l >= -0.001 and t >= -0.001 and r <= sw + 0.001 and b <= sh_h + 0.001:
                continue

            cl, ct = max(0.0, l), max(0.0, t)
            cr, cb = min(sw, r), min(sh_h, b)
            if cr <= cl or cb <= ct:
                sh._element.getparent().remove(sh._element)
                continue

            orig_blob = sh.image.blob
            im = Image.open(io.BytesIO(orig_blob)).convert("RGBA")
            iw, ih = im.size
            blipFill = sh._element.find(qn("p:blipFill"))
            srcRect = blipFill.find(qn("a:srcRect")) if blipFill is not None else None
            sl = int(srcRect.get("l", 0)) / 100000.0 if srcRect is not None else 0.0
            st = int(srcRect.get("t", 0)) / 100000.0 if srcRect is not None else 0.0
            sr = int(srcRect.get("r", 0)) / 100000.0 if srcRect is not None else 0.0
            sb = int(srcRect.get("b", 0)) / 100000.0 if srcRect is not None else 0.0

            vis_x0 = sl * iw
            vis_y0 = st * ih
            vis_w = max((1.0 - sl - sr) * iw, 1.0)
            vis_h = max((1.0 - st - sb) * ih, 1.0)

            fx0, fy0 = (cl - l) / w, (ct - t) / h
            fx1, fy1 = (cr - l) / w, (cb - t) / h

            px0 = max(0, min(iw - 1, int(round(vis_x0 + fx0 * vis_w))))
            py0 = max(0, min(ih - 1, int(round(vis_y0 + fy0 * vis_h))))
            px1 = max(px0 + 1, min(iw, int(round(vis_x0 + fx1 * vis_w))))
            py1 = max(py0 + 1, min(ih, int(round(vis_y0 + fy1 * vis_h))))

            key = (hashlib.sha256(orig_blob).hexdigest(), px0, py0, px1, py1)
            if key not in cache:
                cropped_im = im.crop((px0, py0, px1, py1))
                buf = io.BytesIO()
                cropped_im.save(buf, format="PNG", optimize=True)
                cache[key] = buf.getvalue()

            _, rId = slide.part.get_or_add_image_part(io.BytesIO(cache[key]))
            blip = blipFill.find(qn("a:blip"))
            blip.set(qn("r:embed"), rId)
            if srcRect is not None:
                for attr in ("l", "t", "r", "b"):
                    if attr in srcRect.attrib:
                        del srcRect.attrib[attr]

            sh.left = Inches(cl)
            sh.top = Inches(ct)
            sh.width = Inches(cr - cl)
            sh.height = Inches(cb - ct)
            cropped_count += 1

    return cropped_count


_GLOW_CACHE: dict[tuple[str, str, int, int, int], bytes] = {}


def generate_ambient_glow_png(
    color_hex: str,
    width_px: int = 480,
    height_px: int = 380,
    corner: str = "top_right",
    opacity: float = 0.24,
) -> bytes:
    """Generate a smooth radial-falloff RGBA glow cropped strictly inside its bounding rectangle."""
    key = (color_hex.upper(), corner, width_px, height_px, int(round(opacity * 255)))
    if key in _GLOW_CACHE:
        return _GLOW_CACHE[key]

    s = color_hex.strip().lstrip("#")
    r_c, g_c, b_c = int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)
    max_alpha = max(1, min(255, int(round(opacity * 255))))

    cx = 1.0 if "right" in corner else 0.0
    cy = 0.0 if "top" in corner else 1.0

    # Fast vectorized/row-wise generation using bytes buffer
    rows = bytearray()
    inv_w = 1.0 / max(width_px - 1, 1)
    inv_h = 1.0 / max(height_px - 1, 1)
    for y in range(height_px):
        dy = (y * inv_h - cy)
        dy2 = dy * dy
        for x in range(width_px):
            dx = (x * inv_w - cx)
            d2 = dx * dx + dy2
            if d2 >= 1.0:
                a = 0
            else:
                # Smooth cosine/cubic radial falloff
                falloff = (1.0 - d2) ** 2.2
                a = int(max_alpha * falloff)
            rows.extend((r_c, g_c, b_c, a))

    im = Image.frombytes("RGBA", (width_px, height_px), bytes(rows))
    buf = io.BytesIO()
    im.save(buf, format="PNG", optimize=True)
    data = buf.getvalue()
    _GLOW_CACHE[key] = data
    return data


def add_ambient_glow(
    slide,
    style: dict,
    corner: str | None = None,
    width_in: float = 4.6,
    height_in: float = 3.6,
    opacity: float | None = None,
    color_hex: str | None = None,
):
    """Add an ambient radial glow strictly clipped within slide canvas bounds."""
    glow_cfg = style.get("chrome", {}).get("ambient_glow", {})
    if opacity is None and not glow_cfg.get("enabled", False):
        return None
    c_hex = color_hex or glow_cfg.get("color") or style["palette"]["brand_primary"]
    crn = corner or glow_cfg.get("corner", "top_right")
    op = opacity if opacity is not None else float(glow_cfg.get("opacity", 0.24))

    sw = style["canvas"]["width_in"]
    sh_h = style["canvas"]["height_in"]
    w = min(width_in, sw)
    h = min(height_in, sh_h)
    x = (sw - w) if "right" in crn else 0.0
    y = 0.0 if "top" in crn else (sh_h - h)

    png = generate_ambient_glow_png(c_hex, width_px=360, height_px=280, corner=crn, opacity=op)
    pic = slide.shapes.add_picture(io.BytesIO(png), Inches(x), Inches(y), Inches(w), Inches(h))
    pic.name = f"deco_ambient_glow_{crn}"
    return pic


def add_contained_picture(
    slide,
    blob_or_path: bytes | str | Path,
    box_x: float,
    box_y: float,
    box_w: float,
    box_h: float,
    pad: float = 0.20,
    name: str = "photo_contained",
):
    """Contain-fit a product/3D render at its exact pixel aspect ratio inside a padded frame (zero clipping, zero stretching)."""
    if isinstance(blob_or_path, (str, Path)):
        im = Image.open(blob_or_path)
        raw_stream = open(blob_or_path, "rb")
        close_after = True
    else:
        im = Image.open(io.BytesIO(blob_or_path))
        raw_stream = io.BytesIO(blob_or_path)
        close_after = False
    pw, ph = im.size
    inner_w = max(box_w - 2 * pad, 0.4)
    inner_h = max(box_h - 2 * pad, 0.4)
    scale = min(inner_w / max(pw, 1), inner_h / max(ph, 1))
    dw, dh = pw * scale, ph * scale
    dx = box_x + (box_w - dw) / 2.0
    dy = box_y + (box_h - dh) / 2.0
    pic = slide.shapes.add_picture(raw_stream, Inches(dx), Inches(dy), Inches(dw), Inches(dh))
    if close_after:
        raw_stream.close()
    pic.name = name
    return pic


def add_slide_chrome(
    slide,
    style: dict,
    title_primary: str,
    title_secondary: str | None = None,
    subtitle_primary: str | None = None,
    subtitle_secondary: str | None = None,
    running_label: str | None = None,
    logo_blob_or_path: bytes | str | Path | None = None,
    footer_text: str | None = None,
    lang_mode: str = "zh",
    show_header_rule: bool = False,
) -> dict:
    """
    Build standard airy XPLOPLO/Swiss header, clipped top-right ambient glow,
    logo clearance, optional running label, and subtle footer.
    Returns content bounding box dict: {left, top, width, height}.
    """
    pal = style["palette"]
    grid = style["grid"]
    canvas = style["canvas"]

    set_slide_background(slide, pal["bg_canvas"])
    add_ambient_glow(slide, style)

    ml = grid["margin_left"]
    mr = grid["margin_right"]
    usable_w = canvas["width_in"] - ml - mr

    logo_box = grid["logo_box"]
    logo_bottom = logo_box["top"] + logo_box["height"]

    if logo_blob_or_path is not None:
        if isinstance(logo_blob_or_path, (str, Path)):
            im = Image.open(logo_blob_or_path)
            stream = open(logo_blob_or_path, "rb")
        else:
            im = Image.open(io.BytesIO(logo_blob_or_path))
            stream = io.BytesIO(logo_blob_or_path)
        lw_px, lh_px = im.size
        logo_h = logo_box["height"]
        logo_w = logo_h * (lw_px / max(lh_px, 1))
        pic = slide.shapes.add_picture(
            stream, Inches(logo_box["left"]), Inches(logo_box["top"]), Inches(logo_w), Inches(logo_h)
        )
        if isinstance(logo_blob_or_path, (str, Path)):
            stream.close()
        pic.name = "logo_brand"

    if running_label and style["chrome"].get("header_running_label", True):
        add_styled_textbox(
            slide,
            canvas["width_in"] - mr - 3.6,
            logo_box["top"] + 0.06,
            3.6,
            0.30,
            [{"primary": running_label, "role": "caption", "color": pal["brand_primary"], "bold": True}],
            style,
            lang_mode=lang_mode,
            align=PP_ALIGN.RIGHT,
            name="header_running",
        )

    h2_spec = get_heading_spec(style, "h2", lang_mode)
    title_top = max(grid["title_top"], logo_bottom + 0.14 if logo_blob_or_path else grid["margin_top"])
    blocks = [
        {
            "primary": title_primary,
            "secondary": title_secondary,
            "role": "slide_title",
            "size": h2_spec["primary_pt"],
            "secondary_size": h2_spec["secondary_pt"],
            "bold": h2_spec["bold"],
            "secondary_bold": h2_spec["secondary_bold"],
        }
    ]
    if subtitle_primary:
        blocks.append(
            {
                "primary": subtitle_primary,
                "secondary": subtitle_secondary,
                "role": "body",
                "color": pal["brand_primary"],
                "bold": False,
                "space_before": 4.0,
            }
        )

    title_h = 0.84 if (title_secondary or subtitle_primary) else 0.50
    add_styled_textbox(
        slide,
        ml,
        title_top,
        usable_w * 0.88,
        title_h,
        blocks,
        style,
        lang_mode=lang_mode,
        v_anchor=MSO_ANCHOR.TOP,
        name="title_main",
    )

    rule_top = title_top + title_h + 0.06
    if show_header_rule:
        add_rect(slide, ml, rule_top, usable_w, 0.015, pal["divider"], name="deco_header_rule")

    footer_top = grid["footer_top"]
    if footer_text:
        note_spec = get_heading_spec(style, "note", lang_mode)
        footer_sz = 6.5 if lang_mode in ("zh", "en-zh") else note_spec["primary_pt"]
        add_styled_textbox(
            slide,
            ml,
            footer_top,
            usable_w,
            0.26,
            [{"primary": footer_text, "role": "caption", "size": footer_sz, "color": pal["text_muted"], "bold": False}],
            style,
            lang_mode=lang_mode,
            name="footer_bar",
        )

    content_top = max(grid["content_top"], rule_top + 0.16)
    content_bottom = footer_top - 0.16 if footer_text else canvas["height_in"] - grid["margin_bottom"]
    return {
        "left": ml,
        "top": content_top,
        "width": usable_w,
        "height": max(content_bottom - content_top, 2.0),
    }


def add_photo_grid(
    slide,
    items: list[dict],
    box: dict,
    style: dict,
    cols: int = 2,
    lang_mode: str = "zh",
    centering: tuple[float, float] = (0.5, 0.5),
) -> None:
    """
    Render 1-8 aspect-cropped photos with crisp captions in a Swiss grid.
    Each item: { "image": path_or_bytes, "caption_primary": str, "caption_secondary": str|None, "centering": (x,y) }
    """
    pal = style["palette"]
    gutter = style["grid"]["gutter"]
    n = len(items)
    if n == 0:
        return
    cols = max(1, min(cols, n))
    rows = (n + cols - 1) // cols

    cell_w = (box["width"] - gutter * (cols - 1)) / cols
    row_gap = 0.20
    cell_h = (box["height"] - row_gap * (rows - 1)) / rows
    has_caps = any(it.get("caption_primary") for it in items)
    cap_h = 0.42 if has_caps else 0.0
    img_h = max(cell_h - cap_h - (0.08 if has_caps else 0.0), 0.9)

    for idx, it in enumerate(items):
        r = idx // cols
        c = idx % cols
        x = box["left"] + c * (cell_w + gutter)
        y = box["top"] + r * (cell_h + row_gap)
        add_rect(
            slide,
            x,
            y,
            cell_w,
            img_h,
            pal["bg_surface"],
            line_hex=pal["divider"],
            line_pt=0.75,
            radius_adj=0.0,
            name=f"card_bg_photo_{idx+1}",
        )
        add_fitted_picture(
            slide,
            it["image"],
            x,
            y,
            cell_w,
            img_h,
            centering=it.get("centering", centering),
            name=f"photo_grid_{idx+1}",
        )
        if it.get("caption_primary"):
            add_styled_textbox(
                slide,
                x,
                y + img_h + 0.07,
                cell_w,
                cap_h,
                [
                    {
                        "primary": it["caption_primary"],
                        "secondary": it.get("caption_secondary"),
                        "role": "caption",
                        "color": pal["text_primary"],
                        "bold": True,
                    }
                ],
                style,
                lang_mode=lang_mode,
                name=f"body_photo_cap_{idx+1}",
            )


C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"


def build_swiss_grid(style: dict, n_cols: int = 12, gutter: float = 0.22) -> dict:
    """Return a 12-column (default) Swiss modular grid calculator anchored to style margins."""
    sw = style["canvas"]["width_in"]
    ml = style["grid"]["margin_left"]
    mr = style["grid"]["margin_right"]
    usable_w = sw - ml - mr
    col_w = (usable_w - (n_cols - 1) * gutter) / float(n_cols)

    def col_x(c1: int) -> float:
        return ml + (c1 - 1) * (col_w + gutter)

    def span_w(n: int) -> float:
        return n * col_w + (n - 1) * gutter

    return {
        "col_x": col_x,
        "span_w": span_w,
        "usable_w": usable_w,
        "col_w": col_w,
        "gutter": gutter,
        "ml": ml,
        "mr": mr,
        "sw": sw,
        "sh": style["canvas"]["height_in"],
    }


def split_bold_leadin(text: str) -> tuple[str, str]:
    """
    Split a sentence cleanly into a Bold lead-in headline and Regular detail clause
    without adding or removing a single character (100% strict copy fidelity).
    """
    limit = min(len(text) - 4, 24)
    for idx in range(3, limit):
        if text[idx] in ("，", "；"):
            return (text[: idx + 1], text[idx + 1 :])
    for idx in range(3, min(len(text) - 4, 20)):
        if text[idx] == "、":
            return (text[: idx + 1], text[idx + 1 :])
    return (text, "")


def add_two_tier_spec_textbox(
    slide,
    left_in: float,
    top_in: float,
    w_in: float,
    h_in: float,
    text: str,
    style: dict,
    lead_pt: float = 9.6,
    rest_pt: float = 8.4,
    lead_hex: str = "#0F172A",
    rest_hex: str = "#475569",
    v_anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
    space_before_pt: float = 2.5,
    name: str = "node_spec_item",
):
    """2-tier vertical rhythm: Line 1 = Bold lead-in phrase, Line 2+ = Regular detail."""
    lead, rest = split_bold_leadin(text)
    lines = [{"runs": [(lead, lead_pt, True, lead_hex)], "line_spacing": 1.08}]
    if rest:
        lines.append(
            {
                "runs": [(rest, rest_pt, False, rest_hex)],
                "line_spacing": 1.08,
                "space_before": space_before_pt,
            }
        )
    return add_textbox_runs(
        slide,
        left_in,
        top_in,
        w_in,
        h_in,
        lines,
        style,
        v_anchor=v_anchor,
        name=name,
    )


def add_minimal_safety_footnote(
    slide,
    left_in: float,
    top_in: float,
    w_in: float,
    h_in: float,
    text: str,
    style: dict,
    on_brand: bool = False,
    size_pt: float = 7.8,
    name: str = "node_safety_text",
) -> None:
    """Slim Swiss vertical accent rule + shield_alert icon + compact footnote text."""
    from icons import add_icon

    bar_hex = "#FDE68A" if on_brand else "#D97706"
    ico_hex = "#FDE68A" if on_brand else "#D97706"
    txt_hex = "#F8FAFC" if on_brand else "#78350F"

    add_rect(slide, left_in, top_in + 0.06, 0.035, max(h_in - 0.12, 0.18), bar_hex, name=f"deco_{name}_bar")
    add_icon(slide, "shield_alert", left_in + 0.10, top_in + (h_in - 0.17) / 2.0, 0.17, ico_hex, name=f"deco_{name}_ico")
    add_styled_textbox(
        slide,
        left_in + 0.33,
        top_in + 0.02,
        w_in - 0.33,
        h_in - 0.04,
        [{"primary": text, "role": "caption", "size": size_pt, "color": txt_hex, "bold": False}],
        style,
        lang_mode="zh",
        v_anchor=MSO_ANCHOR.MIDDLE,
        on_brand=on_brand,
        name=name,
    )


def add_photo_contrast_mat(
    slide,
    left_in: float,
    top_in: float,
    w_in: float,
    h_in: float,
    fill_hex: str = "#EFF5FA",
    line_hex: str = "#D4E4F2",
    line_pt: float = 1.0,
    radius_adj: float = 0.02,
    name: str = "card_bg_photo_mat",
):
    """Soft pale-blue/gray backing mat so bright renders and product cutouts pop forward cleanly."""
    return add_rect(
        slide,
        left_in,
        top_in,
        w_in,
        h_in,
        fill_hex=fill_hex,
        line_hex=line_hex,
        line_pt=line_pt,
        radius_adj=radius_adj,
        name=name,
    )


def add_top_running_header(
    slide,
    style: dict,
    logo_blob_or_path: bytes | str | Path,
    motto_items: list[tuple[str, str, float, bool]] | None = None,
    logo_x: float | None = None,
    logo_h: float = 0.34,
) -> None:
    """
    Place brand logo top-left (`logo_brand`) and optional right-aligned running mottos
    (`[(text, hex_color, size_pt, bold), ...]`) cleanly in the top header band (`y = 0.24–0.58"`).
    """
    ml = style["grid"]["margin_left"]
    mr = style["grid"]["margin_right"]
    sw = style["canvas"]["width_in"]
    lx = logo_x if logo_x is not None else ml

    if isinstance(logo_blob_or_path, (str, Path)):
        im = Image.open(logo_blob_or_path)
        stream = open(logo_blob_or_path, "rb")
        close_after = True
    else:
        im = Image.open(io.BytesIO(logo_blob_or_path))
        stream = io.BytesIO(logo_blob_or_path)
        close_after = False
    lw_px, lh_px = im.size
    logo_w = logo_h * (lw_px / max(lh_px, 1))
    pic = slide.shapes.add_picture(stream, Inches(lx), Inches(0.24), Inches(logo_w), Inches(logo_h))
    if close_after:
        stream.close()
    pic.name = "logo_brand"

    if not motto_items:
        return

    cur_right = sw - mr
    for idx in range(len(motto_items) - 1, -1, -1):
        txt, hex_col, sz_pt, is_bold = motto_items[idx]
        est_w = 0.0
        for ch in txt:
            est_w += (sz_pt / 72.0) * (1.05 if CJK_RE.match(ch) else 0.56)
        box_w = min(max(est_w + 0.16, 0.60), max(cur_right - 5.20, 0.80))
        box_x = cur_right - box_w
        add_styled_textbox(
            slide,
            box_x,
            0.28,
            box_w,
            0.24,
            [{"primary": txt, "role": "caption", "size": sz_pt, "color": hex_col, "bold": is_bold}],
            style,
            lang_mode="zh" if CJK_RE.search(txt) else "en",
            align=PP_ALIGN.RIGHT,
            v_anchor=MSO_ANCHOR.MIDDLE,
            name=f"header_motto_{idx+1}",
        )
        cur_right = box_x - 0.14


def configure_doughnut_chart(
    gf,
    first_slice_deg: int = 270,
    hole_size_pct: int = 54,
    slice_colors: list[str] | None = None,
) -> None:
    """Configure OOXML <c:firstSliceAng>, <c:holeSize>, solid slice fills, and crisp white borders."""
    gf.chart.has_legend = False
    gf.chart.has_title = False
    plot = gf.chart.plots[0]
    plot.has_data_labels = False

    plot_el = plot._element
    for tag in ("c:firstSliceAng", "c:holeSize"):
        for existing in list(plot_el.findall(qn(tag))):
            plot_el.remove(existing)

    ext_lst = plot_el.find(qn("c:extLst"))
    fsa_el = parse_xml(f'<c:firstSliceAng xmlns:c="{C_NS}" val="{int(first_slice_deg) % 360}"/>')
    hole_el = parse_xml(f'<c:holeSize xmlns:c="{C_NS}" val="{max(10, min(90, int(hole_size_pct)))}"/>')
    if ext_lst is not None:
        idx = list(plot_el).index(ext_lst)
        plot_el.insert(idx, hole_el)
        plot_el.insert(idx, fsa_el)
    else:
        plot_el.append(fsa_el)
        plot_el.append(hole_el)

    if slice_colors:
        for pi, col_hex in enumerate(slice_colors):
            pt = plot.series[0].points[pi]
            pt.format.fill.solid()
            pt.format.fill.fore_color.rgb = hex_to_rgb(col_hex)
            pt.format.line.color.rgb = hex_to_rgb("#FFFFFF")
            pt.format.line.width = Pt(2.0)


def clone_picture_or_svg_to_slide(src_slide, src_shape, dst_slide, new_name: str | None = None):
    """
    Clone any Picture shape — including modern Office SVG (<asvg:svgBlip>) logos/graphics
    where `src_shape.image` raises `ValueError: no embedded image` — preserving exact position,
    aspect size, and relationship part binding.
    """
    el = copy.deepcopy(src_shape._element)
    ns_r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    for node in el.iter():
        if node.tag.endswith("svgBlip") or node.tag.endswith("blip"):
            old_rid = node.get(f"{{{ns_r}}}embed")
            if old_rid and old_rid in src_slide.part.rels:
                target_part = src_slide.part.rels[old_rid].target_part
                new_rid = dst_slide.part.relate_to(target_part, RT.IMAGE)
                node.set(f"{{{ns_r}}}embed", new_rid)
    if new_name is not None:
        nv = el.find(qn("p:nvPicPr"))
        if nv is not None:
            c_nv_pr = nv.find(qn("p:cNvPr"))
            if c_nv_pr is not None:
                c_nv_pr.set("name", new_name)
    dst_slide.shapes._spTree.append(el)
    return dst_slide.shapes[-1]


def normalize_copy_text(text: str) -> str:
    """Normalize tabs/newlines/multiple spaces to single spaces without altering characters."""
    if not text:
        return ""
    return re.sub(r"\s+", " ", text.replace("\x0b", " ")).strip()


def extract_deck_copy_manifest(prs_or_path: str | Path | object) -> dict:
    """Extract per-slide verbatim text units from a PPTX for strict copy-fidelity auditing."""
    prs = Presentation(str(prs_or_path)) if isinstance(prs_or_path, (str, Path)) else prs_or_path
    slides_data = []
    for s_idx, slide in enumerate(prs.slides, 1):
        units = []
        for sh in _iter_shapes_recursive(slide.shapes):
            if sh.has_text_frame:
                txt = normalize_copy_text(sh.text_frame.text)
                if txt:
                    units.append(txt)
            if sh.has_table:
                for row in sh.table.rows:
                    for cell in row.cells:
                        txt = normalize_copy_text(cell.text_frame.text)
                        if txt:
                            units.append(txt)
        slides_data.append({"slide": s_idx, "texts": units})
    return {"slides": slides_data}


def save_copy_manifest(manifest: dict, out_path: str | Path) -> None:
    p = Path(out_path)
    p.parent.mkdir(parents=True, exist_ok=True)
    with p.open("w", encoding="utf-8") as fh:
        json.dump(manifest, fh, ensure_ascii=False, indent=2)


def next_version_path(src_path: str | Path, tag: str = "v2_optimized") -> Path:
    """Return an incremented, non-colliding output .pptx path in the same folder."""
    src = Path(src_path)
    stem = src.stem
    candidate = src.with_name(f"{stem}_{tag}{src.suffix}")
    counter = 2
    while candidate.exists():
        candidate = src.with_name(f"{stem}_{tag}_{counter}{src.suffix}")
        counter += 1
    return candidate


def _load_pil_font_fallback(candidates: list[str], size_px: int):
    for fp in candidates:
        p = Path(fp)
        if p.exists():
            try:
                return ImageFont.truetype(str(p), size_px)
            except Exception:
                continue
    return ImageFont.load_default()


def prepare_aligned_circular_portrait(
    src_path: str | Path,
    out_path: str | Path,
    cx_raw: float,
    ey_raw: float,
    ipd_raw: float,
    out_px: int = 720,
    target_ipd: float = 116.0,
    target_ey_frac: float = 0.565,
) -> Path:
    """
    Scale & translate a portrait by inter-pupillary distance so all faces in a horizontal
    row share identical optical head size and an exact horizontal eye-line inside a
    4x-supersampled borderless circular mask (with seamless background edge extension).
    """
    import numpy as np

    out_p = Path(out_path)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    scale = target_ipd / max(float(ipd_raw), 1.0)

    with Image.open(src_path) as im:
        rgb = im.convert("RGB")
        rw = max(16, int(round(rgb.width * scale)))
        rh = max(16, int(round(rgb.height * scale)))
        resized = rgb.resize((rw, rh), Image.Resampling.LANCZOS)

    arr = np.array(resized)
    paper = arr[4 : min(20, rh), 4 : min(20, rw)].mean(axis=(0, 1)).astype(np.uint8)
    canvas = np.empty((out_px, out_px, 3), dtype=np.uint8)
    canvas[:, :] = paper

    ox = int(round(out_px / 2.0 - cx_raw * scale))
    oy = int(round(out_px * target_ey_frac - ey_raw * scale))

    sx0, sy0 = max(0, -ox), max(0, -oy)
    sx1, sy1 = min(rw, out_px - ox), min(rh, out_px - oy)
    dx0, dy0 = max(0, ox), max(0, oy)
    dx1, dy1 = dx0 + (sx1 - sx0), dy0 + (sy1 - sy0)
    if sx1 > sx0 and sy1 > sy0:
        canvas[dy0:dy1, dx0:dx1] = arr[sy0:sy1, sx0:sx1]
        if dx0 > 0:
            canvas[dy0:dy1, :dx0] = arr[sy0:sy1, sx0 : sx0 + 1]
        if dx1 < out_px:
            canvas[dy0:dy1, dx1:] = arr[sy0:sy1, sx1 - 1 : sx1]
        if dy1 < out_px:
            canvas[dy1:, :] = canvas[dy1 - 1 : dy1, :]

    rgba = Image.fromarray(canvas, mode="RGB").convert("RGBA")
    ss = 4
    mask_big = Image.new("L", (out_px * ss, out_px * ss), 0)
    ImageDraw.Draw(mask_big).ellipse((0, 0, out_px * ss - 1, out_px * ss - 1), fill=255)
    rgba.putalpha(mask_big.resize((out_px, out_px), Image.Resampling.LANCZOS))
    rgba.save(out_p, format="PNG")
    return out_p


def make_photo_placeholder_png(
    out_path: str | Path,
    w_in: float,
    h_in: float,
    tag_en: str,
    title_zh: str,
    hint_zh: str = "右键 → 更改图片（建议替换实拍横图）",
    corner_in: float = 0.0,
    dpi: int = 250,
) -> Path:
    """
    Generate a high-DPI ice-blue dot-grid photo placeholder PNG for 1-click PowerPoint
    `Change Picture`. Set `corner_in=0.0` for flush split-card / zone edges or `0.14` for rounded tiles.
    """
    out_p = Path(out_path)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    pw = max(240, int(round(w_in * dpi)))
    ph = max(180, int(round(h_in * dpi)))
    rad = max(0, int(round(corner_in * dpi)))

    fill_layer = Image.new("RGBA", (pw, ph), (240, 247, 253, 255))
    draw = ImageDraw.Draw(fill_layer)

    step = 34
    for gx in range(step, pw - 14, step):
        for gy in range(step, ph - 14, step):
            draw.ellipse((gx - 1, gy - 1, gx + 1, gy + 1), fill=(210, 230, 246, 255))

    pad = 16
    if rad > 0:
        draw.rounded_rectangle((pad, pad, pw - pad, ph - pad), radius=max(8, rad - 8), outline=(168, 210, 239, 255), width=2)
    else:
        draw.rectangle((pad, pad, pw - pad, ph - pad), outline=(168, 210, 239, 255), width=2)

    cx = pw // 2
    compact = ph < 750
    cy = int(ph * (0.31 if compact else 0.35))
    iw, ih = (64, 46) if compact else (78, 56)
    ix0, iy0, ix1, iy1 = cx - iw // 2, cy - ih // 2, cx + iw // 2, cy + ih // 2
    draw.rounded_rectangle((ix0, iy0, ix1, iy1), radius=8, fill=(255, 255, 255, 255), outline=(46, 150, 216, 255), width=3)
    draw.ellipse((ix0 + int(iw * 0.16), iy0 + int(ih * 0.18), ix0 + int(iw * 0.33), iy0 + int(ih * 0.38)), fill=(109, 184, 232, 255))
    draw.polygon([(ix0 + 6, iy1 - 5), (ix0 + int(iw * 0.38), iy0 + int(ih * 0.44)), (ix0 + int(iw * 0.60), iy1 - 6)], fill=(147, 204, 239, 255))
    draw.polygon([(ix0 + int(iw * 0.40), iy1 - 6), (ix0 + int(iw * 0.69), iy0 + int(ih * 0.30)), (ix1 - 6, iy1 - 6)], fill=(46, 150, 216, 255))

    f_en = _load_pil_font_fallback([r"C:\Windows\Fonts\Inter-SemiBold.ttf", r"C:\Windows\Fonts\arialbd.ttf"], max(15, int(dpi * (0.066 if compact else 0.076))))
    f_zh_t = _load_pil_font_fallback([r"C:\Windows\Fonts\msyhbd.ttc", r"C:\Windows\Fonts\simhei.ttf"], max(22, int(dpi * (0.098 if compact else 0.115))))
    f_zh_h = _load_pil_font_fallback([r"C:\Windows\Fonts\msyh.ttc", r"C:\Windows\Fonts\simhei.ttf"], max(14, int(dpi * (0.060 if compact else 0.070))))

    draw.text((cx, int(ph * (0.53 if compact else 0.56))), tag_en, fill=(46, 150, 216, 255), font=f_en, anchor="mm")
    draw.text((cx, int(ph * (0.68 if compact else 0.69))), title_zh, fill=(31, 31, 31, 255), font=f_zh_t, anchor="mm")
    draw.text((cx, int(ph * (0.83 if compact else 0.82))), hint_zh, fill=(102, 114, 126, 255), font=f_zh_h, anchor="mm")

    if rad > 0:
        ss = 4
        mask_big = Image.new("L", (pw * ss, ph * ss), 0)
        ImageDraw.Draw(mask_big).rounded_rectangle((0, 0, pw * ss, ph * ss), radius=rad * ss, fill=255)
        canvas = Image.new("RGBA", (pw, ph), (0, 0, 0, 0))
        canvas.paste(fill_layer, (0, 0), mask_big.resize((pw, ph), Image.Resampling.LANCZOS))
        canvas.save(out_p, format="PNG")
    else:
        fill_layer.save(out_p, format="PNG")
    return out_p


def render_split_photo_cards(
    slide,
    style: dict,
    cards: list[dict],
    top_in: float = 1.85,
    photo_h_in: float = 2.35,
    card_bottom_in: float = 6.72,
    gap_in: float = 0.20,
    brand_hex: str | None = None,
    divider_hex: str = "#7CC0E8",
    prefix: str = "s_split",
) -> None:
    """
    Signature 3-column (or N-column) split-card layout: flush full-width top photo or
    placeholder seamlessly overlapping a rounded solid-brand bottom info panel.
    """
    from icons import add_icon

    ml = style["grid"]["margin_left"]
    mr = style["grid"]["margin_right"]
    sw = style["canvas"]["width_in"]
    cw_total = sw - ml - mr
    n = max(1, len(cards))
    cw = (cw_total - gap_in * (n - 1)) / n
    fill_col = brand_hex or style["palette"]["brand_primary"]
    card_top = top_in + photo_h_in - 0.68
    card_h = max(1.6, card_bottom_in - card_top)
    pad_x = 0.24
    inner_w = cw - pad_x * 2

    for idx, c in enumerate(cards):
        cx = ml + idx * (cw + gap_in)
        add_rect(
            slide,
            cx,
            card_top,
            cw,
            card_h,
            fill_hex=fill_col,
            radius_adj=0.0675,
            name=f"deco_{prefix}_card_{idx+1}",
        )
        pic = slide.shapes.add_picture(str(c["photo_path"]), Inches(cx), Inches(top_in), Inches(cw), Inches(photo_h_in))
        pic.name = f"photo_{prefix}_{idx+1}"

        ico_y = top_in + photo_h_in + 0.22
        if c.get("icon"):
            add_icon(slide, c["icon"], cx + pad_x, ico_y, 0.34, "#FFFFFF", name=f"deco_{prefix}_ico_{idx+1}")

        title_lines = [{"runs": [(c["title_en"], 14.5, True, "#FFFFFF")], "line_spacing": 1.0}]
        if c.get("title_zh"):
            title_lines.append({"runs": [(c["title_zh"], 8.5, True, "#E8F5FC")], "line_spacing": 1.0, "space_before": 1.5})
        add_textbox_runs(
            slide,
            cx + (0.68 if c.get("icon") else pad_x),
            ico_y - 0.05,
            cw - (0.88 if c.get("icon") else pad_x * 2),
            0.48,
            title_lines,
            style,
            v_anchor=MSO_ANCHOR.MIDDLE,
            name=f"node_{prefix}_t_{idx+1}",
        )

        div_y = ico_y + 0.54
        add_rect(slide, cx + pad_x, div_y, inner_w, 0.012, divider_hex, name=f"deco_{prefix}_div_{idx+1}")

        cur_y = div_y + 0.10
        if c.get("tagline_en"):
            tag_lines = [{"runs": [(c["tagline_en"], 9.5, True, "#FFFFFF")], "line_spacing": 1.0}]
            if c.get("tagline_zh"):
                tag_lines.append({"runs": [(c["tagline_zh"], 7.2, False, "#E0F2FE")], "line_spacing": 1.0, "space_before": 1.5})
            add_textbox_runs(
                slide,
                cx + pad_x,
                cur_y,
                inner_w,
                0.40,
                tag_lines,
                style,
                name=f"node_{prefix}_tag_{idx+1}",
            )
            cur_y += 0.48

        body_lines = [{"runs": [(c["body_en"], 8.8, True, "#FFFFFF")], "line_spacing": 1.0}]
        if c.get("body_zh"):
            body_lines.append({"runs": [(c["body_zh"], 7.0, False, "#E0F2FE")], "line_spacing": 1.0, "space_before": 3.0})
        add_textbox_runs(
            slide,
            cx + pad_x,
            cur_y,
            inner_w,
            max(0.55, card_bottom_in - cur_y - 0.12),
            body_lines,
            style,
            name=f"node_{prefix}_b_{idx+1}",
        )
