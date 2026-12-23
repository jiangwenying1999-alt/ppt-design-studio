#!/usr/bin/env python3
"""
Stage-2 PowerPoint COM utility:
- Reinforces NameAscii / NameOther / NameFarEast fonts across all slides & groups
- Safely tight-fits textboxes using BoundWidth / BoundHeight / Lines().Count
- Optionally verifies native editability (node_* textboxes & chart_* ChartData)
- Exports 1280x720 PNG renders per slide
Gracefully falls back when win32com / PowerPoint COM is unavailable.
"""

from __future__ import annotations

import argparse
import json
import math
import os
from pathlib import Path
import shutil
import sys

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from style_loader import load_style

PP_ALIGN_LEFT = 1
PP_ALIGN_CENTER = 2
PP_ALIGN_RIGHT = 3
MSO_ANCHOR_TOP = 1
MSO_ANCHOR_MIDDLE = 3
MSO_ANCHOR_BOTTOM = 4
MSO_GROUP = 6
MSO_TRUE = -1


def _get_primary_alignment(sh) -> int:
    tr = sh.TextFrame.TextRange
    for pi in range(1, tr.Paragraphs().Count + 1):
        p = tr.Paragraphs(pi)
        if p.Text.strip():
            al = p.ParagraphFormat.Alignment
            if al in (PP_ALIGN_LEFT, PP_ALIGN_CENTER, PP_ALIGN_RIGHT):
                return al
    return PP_ALIGN_LEFT


def _set_com_dual_fonts(sh, latin_font: str, cjk_font: str) -> None:
    tr = sh.TextFrame.TextRange
    for pi in range(1, tr.Paragraphs().Count + 1):
        p = tr.Paragraphs(pi)
        for ri in range(1, p.Runs().Count + 1):
            r = p.Runs(ri)
            if r.Text:
                r.Font.NameAscii = latin_font
                r.Font.NameOther = latin_font
                r.Font.NameFarEast = cjk_font


def _fit_textbox_tight(sh, keep_width: bool = False, snug_width: bool = False) -> bool:
    tf = sh.TextFrame
    tr = tf.TextRange
    if not tr.Text.strip():
        return False
    if sh.Width <= 24.0 and sh.Height <= 24.0 and len(tr.Text.strip()) <= 3:
        return False

    align = _get_primary_alignment(sh)
    v_anchor = tf.VerticalAnchor
    old_left, old_top, old_w, old_h = sh.Left, sh.Top, sh.Width, sh.Height
    old_right = old_left + old_w
    old_cx = old_left + old_w / 2.0
    old_cy = old_top + old_h / 2.0
    old_bottom = old_top + old_h

    tf.MarginLeft = 0
    tf.MarginRight = 0
    tf.MarginTop = 0
    tf.MarginBottom = 0

    for pi in range(1, tr.Paragraphs().Count + 1):
        p = tr.Paragraphs(pi)
        if p.Text.strip():
            p.ParagraphFormat.LineRuleWithin = MSO_TRUE
            p.ParagraphFormat.SpaceWithin = 1.0

    orig_lines = tr.Lines().Count
    line_widths = [tr.Lines(i).BoundWidth for i in range(1, orig_lines + 1)] if orig_lines > 0 else []
    bw = max(line_widths) if line_widths else tr.BoundWidth
    bh = tr.BoundHeight
    if bw <= 0.1 or bh <= 0.1:
        return False

    if not keep_width:
        pad_w = 4.0 if (orig_lines == 1 or snug_width) else 6.0
        target_w = bw + pad_w
        if target_w < old_w - 1.0:
            sh.Width = target_w
            for _ in range(12):
                if tr.Lines().Count <= orig_lines:
                    break
                sh.Width = min(old_w, sh.Width + 2.0)
            if tr.Lines().Count > orig_lines:
                sh.Width = old_w

    bh2 = tr.BoundHeight
    sh.Height = bh2 + 2.0

    if align == PP_ALIGN_RIGHT:
        sh.Left = old_right - sh.Width
    elif align == PP_ALIGN_CENTER:
        sh.Left = old_cx - sh.Width / 2.0
    else:
        sh.Left = old_left

    if v_anchor == MSO_ANCHOR_MIDDLE:
        sh.Top = old_cy - sh.Height / 2.0
    elif v_anchor == MSO_ANCHOR_BOTTOM:
        sh.Top = old_bottom - sh.Height
    else:
        sh.Top = old_top

    return True


def _iter_com_shapes(shapes):
    for i in range(1, shapes.Count + 1):
        sh = shapes(i)
        yield sh
        try:
            if sh.Type == MSO_GROUP:
                yield from _iter_com_shapes(sh.GroupItems)
        except Exception:
            pass


def _parse_slide_list(slides_arg: str | None, total: int) -> list[int]:
    if not slides_arg:
        return list(range(1, total + 1))
    result = []
    for part in slides_arg.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            for idx in range(int(a), int(b) + 1):
                if 1 <= idx <= total:
                    result.append(idx)
        else:
            idx = int(part)
            if 1 <= idx <= total:
                result.append(idx)
    return sorted(set(result))


def _safe_com_get(getter, default=None):
    """Safely evaluate a COM property getter, returning default on error."""
    try:
        return getter()
    except Exception:
        return default


def _capture_com_inventory(prs) -> dict[tuple[int, int], dict]:
    """Snapshot per-slide top-level shape geometry, text, font size, and crop state."""
    inventory: dict[tuple[int, int], dict] = {}
    for s_idx in range(1, prs.Slides.Count + 1):
        slide = prs.Slides(s_idx)
        for sh_idx in range(1, slide.Shapes.Count + 1):
            sh = slide.Shapes(sh_idx)
            has_text = bool(_safe_com_get(lambda: sh.HasTextFrame and sh.TextFrame.HasText, False))
            text = ""
            font_size = None
            if has_text:
                text = str(_safe_com_get(lambda: sh.TextFrame.TextRange.Text, "") or "")
                raw_sz = _safe_com_get(lambda: sh.TextFrame.TextRange.Paragraphs(1).Font.Size, None)
                if isinstance(raw_sz, (int, float)) and raw_sz > 0:
                    font_size = float(raw_sz)
            inventory[(s_idx, sh_idx)] = {
                "name": str(_safe_com_get(lambda: sh.Name, "") or ""),
                "type": int(_safe_com_get(lambda: sh.Type, 0) or 0),
                "left": float(_safe_com_get(lambda: sh.Left, 0.0) or 0.0),
                "top": float(_safe_com_get(lambda: sh.Top, 0.0) or 0.0),
                "width": float(_safe_com_get(lambda: sh.Width, 0.0) or 0.0),
                "height": float(_safe_com_get(lambda: sh.Height, 0.0) or 0.0),
                "text": text,
                "font_size": font_size,
                "crop_left": float(_safe_com_get(lambda: sh.PictureFormat.CropLeft, 0.0) or 0.0),
                "crop_right": float(_safe_com_get(lambda: sh.PictureFormat.CropRight, 0.0) or 0.0),
                "crop_top": float(_safe_com_get(lambda: sh.PictureFormat.CropTop, 0.0) or 0.0),
                "crop_bottom": float(_safe_com_get(lambda: sh.PictureFormat.CropBottom, 0.0) or 0.0),
            }
    return inventory


def _assert_safe_mutations(
    before: dict[tuple[int, int], dict],
    after: dict[tuple[int, int], dict],
    fit_slide_set: set[int] | None,
    skip_fit: bool,
) -> list[str]:
    """Verify COM tight-fit only mutates allowed geometry on targeted slides."""
    violations: list[str] = []
    if set(before.keys()) != set(after.keys()):
        violations.append(f"Shape inventory keys changed: before={len(before)}, after={len(after)}")
        return violations

    protected_prefixes = ("card_bg_", "deco_", "bg_", "photo_", "logo_brand")
    geom_fields = ("left", "top", "width", "height")
    crop_fields = ("crop_left", "crop_right", "crop_top", "crop_bottom")

    for key, b_item in before.items():
        s_idx, _ = key
        a_item = after[key]
        nm = b_item["name"]
        label = f"S{s_idx} '{nm or key[1]}'"

        if a_item["name"] != nm or a_item["type"] != b_item["type"]:
            violations.append(f"{label}: identity changed ({nm}/{b_item['type']} -> {a_item['name']}/{a_item['type']})")
            continue

        if a_item["text"] != b_item["text"]:
            violations.append(f"{label}: text mutated unexpectedly")

        for cf in crop_fields:
            if abs(a_item[cf] - b_item[cf]) > 0.01:
                violations.append(f"{label}: {cf} mutated ({b_item[cf]:.2f} -> {a_item[cf]:.2f})")

        slide_untouched = skip_fit or (fit_slide_set is not None and s_idx not in fit_slide_set)
        if slide_untouched:
            for gf in geom_fields:
                if abs(a_item[gf] - b_item[gf]) > 0.5:
                    violations.append(f"{label}: untouched slide changed {gf} ({b_item[gf]:.2f} -> {a_item[gf]:.2f})")
            b_sz, a_sz = b_item["font_size"], a_item["font_size"]
            if b_sz is not None and a_sz is not None and abs(a_sz - b_sz) > 0.5:
                violations.append(f"{label}: untouched slide changed font_size ({b_sz:.1f} -> {a_sz:.1f})")
            continue

        b_sz, a_sz = b_item["font_size"], a_item["font_size"]
        if not nm.startswith("title_") and b_sz is not None and a_sz is not None and abs(a_sz - b_sz) > 0.5:
            violations.append(f"{label}: non-title font_size mutated ({b_sz:.1f} -> {a_sz:.1f})")

        if nm.startswith(protected_prefixes):
            for gf in geom_fields:
                if abs(a_item[gf] - b_item[gf]) > 0.5:
                    violations.append(f"{label}: protected shape changed {gf} ({b_item[gf]:.2f} -> {a_item[gf]:.2f})")

    return violations


def _build_montage_sheet(
    png_paths: list[str],
    out_path: Path,
    cols: int = 4,
    thumb_w: int = 480,
) -> str | None:
    """Stitch slide PNGs into a numbered contact-sheet montage for rhythm review."""
    if not png_paths:
        return None
    try:
        from PIL import Image, ImageDraw, ImageFont
    except ImportError:
        print("WARNING: Pillow not installed; skipped montage contact-sheet generation.")
        return None

    existing = [Path(p) for p in png_paths if Path(p).is_file()]
    if not existing:
        return None

    with Image.open(existing[0]) as first_im:
        src_w, src_h = first_im.size
    thumb_h = max(1, round(thumb_w * src_h / max(1, src_w)))
    cols = max(1, min(cols, len(existing)))
    rows = math.ceil(len(existing) / cols)
    pad = 24
    canvas_w = pad + cols * (thumb_w + pad)
    canvas_h = pad + rows * (thumb_h + pad)

    canvas = Image.new("RGB", (canvas_w, canvas_h), (241, 245, 249))
    draw = ImageDraw.Draw(canvas)
    font = ImageFont.load_default()

    for idx, p in enumerate(existing):
        r = idx // cols
        c = idx % cols
        x = pad + c * (thumb_w + pad)
        y = pad + r * (thumb_h + pad)
        with Image.open(p) as im:
            tile = im.convert("RGB").resize((thumb_w, thumb_h), Image.Resampling.LANCZOS)
        canvas.paste(tile, (x, y))
        draw.rectangle([x - 1, y - 1, x + thumb_w, y + thumb_h], outline=(203, 213, 225), width=1)
        badge_text = f"S{idx + 1:02d}"
        draw.rectangle([x + 8, y + 8, x + 46, y + 28], fill=(15, 23, 42))
        draw.text((x + 14, y + 12), badge_text, fill=(255, 255, 255), font=font)

    out_path = Path(out_path).resolve()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(str(out_path), format="PNG")
    return str(out_path)


def run_com_stage2(
    input_pptx: str,
    output_pptx: str,
    style: dict,
    render_dir: str | None = None,
    slides_arg: str | None = None,
    fit_slides_arg: str | None = None,
    skip_fit: bool = False,
    verify_editable: bool = False,
    montage: str | None = None,
    assert_safe_mutation: bool = False,
    snug_nodes: bool = False,
) -> dict:
    in_path = Path(input_pptx).resolve()
    out_path = Path(output_pptx).resolve()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    if in_path != out_path:
        shutil.copy2(in_path, out_path)

    latin_font = style["typography"]["latin_font"]
    cjk_font = style["typography"]["cjk_font"]
    logo_bottom_pt = (style["grid"]["logo_box"]["top"] + style["grid"]["logo_box"]["height"]) * 72.0
    title_min_top_pt = max(style["grid"]["title_top"] * 72.0, logo_bottom_pt + 0.14 * 72.0)
    printable_w_pt = (
        style["canvas"]["width_in"] - style["grid"]["margin_left"] - style["grid"]["margin_right"]
    ) * 72.0

    try:
        import win32com.client
    except ImportError:
        msg = "win32com not installed; skipped PowerPoint COM tight-fit and PNG export (heuristic fallback)."
        print(f"WARNING: {msg}")
        return {"com_available": False, "message": msg, "output_pptx": str(out_path)}

    try:
        ppt = win32com.client.Dispatch("PowerPoint.Application")
    except Exception as exc:
        msg = f"PowerPoint COM unavailable ({exc}); skipped COM tight-fit and PNG export."
        print(f"WARNING: {msg}")
        return {"com_available": False, "message": msg, "output_pptx": str(out_path)}

    fitted = 0
    editable_nodes = 0
    editable_charts = 0
    chart_errors: list[str] = []
    exported: list[str] = []
    mutation_violations: list[str] = []
    montage_path: str | None = None

    prs = ppt.Presentations.Open(str(out_path), WithWindow=False)
    try:
        fit_slide_set = set(_parse_slide_list(fit_slides_arg, prs.Slides.Count)) if fit_slides_arg else None
        before_inv = _capture_com_inventory(prs) if assert_safe_mutation else None
        for s_idx in range(1, prs.Slides.Count + 1):
            slide = prs.Slides(s_idx)
            slide_has_logo = any(
                (sh.Name == "logo_brand")
                for sh in _iter_com_shapes(slide.Shapes)
            )
            do_fit_slide = not skip_fit and (fit_slide_set is None or s_idx in fit_slide_set)
            for sh in _iter_com_shapes(slide.Shapes):
                try:
                    if sh.HasChart:
                        if verify_editable:
                            try:
                                cnt = sh.Chart.SeriesCollection().Count
                                _ = sh.Chart.ChartData
                                if cnt >= 1:
                                    editable_charts += 1
                                else:
                                    chart_errors.append(f"S{s_idx} {sh.Name}: 0 series")
                            except Exception as exc:
                                chart_errors.append(f"S{s_idx} {sh.Name}: {exc}")
                        continue
                except Exception:
                    pass

                try:
                    has_tf = sh.HasTextFrame and sh.TextFrame.HasText
                except Exception:
                    has_tf = False
                if not has_tf:
                    continue

                tr = sh.TextFrame.TextRange
                if not tr.Text.strip():
                    continue

                nm = sh.Name or ""
                if nm.startswith("node_"):
                    editable_nodes += 1

                if not do_fit_slide:
                    continue

                is_protected = nm.startswith(("card_bg_", "deco_", "bg_", "组合"))
                if is_protected:
                    orig_left, orig_top, orig_w, orig_h = sh.Left, sh.Top, sh.Width, sh.Height
                    try:
                        sh.TextFrame.AutoSize = 0
                    except Exception:
                        pass
                    _set_com_dual_fonts(sh, latin_font, cjk_font)
                    try:
                        sh.Left, sh.Top, sh.Width, sh.Height = orig_left, orig_top, orig_w, orig_h
                    except Exception:
                        pass
                    continue

                _set_com_dual_fonts(sh, latin_font, cjk_font)

                if nm.startswith("title_") and not nm.startswith("title_cover"):
                    sh.TextFrame.VerticalAnchor = MSO_ANCHOR_TOP
                    if slide_has_logo and sh.Top < title_min_top_pt:
                        sh.Top = title_min_top_pt
                    p1 = tr.Paragraphs(1)
                    while (p1.BoundWidth > printable_w_pt * 0.92 or p1.Lines().Count > 1) and p1.Font.Size > 20.0:
                        p1.Font.Size -= 1.0

                # Preserve exact column geometry for multi-line bodies/nodes inside cards unless --snug-nodes is requested
                is_snug_node = snug_nodes and nm.startswith("node_")
                keep_w = False if is_snug_node else nm.startswith(("node_", "body_", "footer_", "header_"))
                if _fit_textbox_tight(sh, keep_width=keep_w, snug_width=is_snug_node):
                    fitted += 1

        if assert_safe_mutation and before_inv is not None:
            after_inv = _capture_com_inventory(prs)
            mutation_violations = _assert_safe_mutations(before_inv, after_inv, fit_slide_set, skip_fit)

        prs.Save()

        if render_dir:
            rdir = Path(render_dir).resolve()
            rdir.mkdir(parents=True, exist_ok=True)
            for s_idx in _parse_slide_list(slides_arg, prs.Slides.Count):
                png_path = rdir / f"slide_{s_idx:02d}.png"
                prs.Slides(s_idx).Export(str(png_path), "PNG", 1280, 720)
                exported.append(str(png_path))
            if montage and exported:
                target_montage = (rdir / "montage.png") if montage == "auto" else Path(montage)
                montage_path = _build_montage_sheet(exported, target_montage)
    finally:
        prs.Close()
        ppt.Quit()

    return {
        "com_available": True,
        "output_pptx": str(out_path),
        "fitted_textboxes": fitted,
        "editable_nodes_checked": editable_nodes,
        "editable_charts_verified": editable_charts,
        "chart_errors": chart_errors,
        "mutation_violations": mutation_violations,
        "exported_pngs": exported,
        "montage_path": montage_path,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="PowerPoint COM dual-font, tight-fit, editability check, and PNG renderer")
    parser.add_argument("--input", required=True, help="Input .pptx path")
    parser.add_argument("--output", required=True, help="Output .pptx path")
    parser.add_argument("--style", required=True, help="Style ID or path to style .json")
    parser.add_argument("--render-dir", default=None, help="Directory to export 1280x720 PNGs")
    parser.add_argument("--slides", default=None, help="Comma-separated slide indices/ranges to export as PNG, e.g. '1,2,4-6'")
    parser.add_argument("--fit-slides", default=None, help="Comma-separated slide indices/ranges to COM dual-font + tight-fit (default: all)")
    parser.add_argument("--skip-fit", action="store_true", help="Only reinforce fonts / verify / render without resizing boxes")
    parser.add_argument("--verify-editable", action="store_true", help="Verify native editable nodes and native ChartData")
    parser.add_argument("--montage", nargs="?", const="auto", default=None, help="Stitch exported PNGs into a contact-sheet montage (default <render-dir>/montage.png)")
    parser.add_argument("--assert-safe-mutation", action="store_true", help="Assert COM tight-fit only mutates allowed geometry on target slides")
    parser.add_argument("--snug-nodes", action="store_true", help="Snug-fit node_* textbox widths to max line BoundWidth + 4pt while preserving alignment and line counts")
    args = parser.parse_args()

    style = load_style(args.style)
    res = run_com_stage2(
        args.input,
        args.output,
        style,
        render_dir=args.render_dir,
        slides_arg=args.slides,
        fit_slides_arg=args.fit_slides,
        skip_fit=args.skip_fit,
        verify_editable=args.verify_editable,
        montage=args.montage,
        assert_safe_mutation=args.assert_safe_mutation,
        snug_nodes=args.snug_nodes,
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))
    if res.get("chart_errors") or res.get("mutation_violations"):
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
