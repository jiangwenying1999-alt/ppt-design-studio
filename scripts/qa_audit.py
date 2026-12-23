#!/usr/bin/env python3
"""
Automated QA Audit CLI (v1.5):
Checks hard rules + advisories and outputs PASS/FAIL JSON report + exit code 0/1.
1. Dual-script OOXML font integrity (<a:ea> + <a:latin>, zero SimSun fallback)
2. Logo safe-zone clearance
3. Canvas boundary overflow
4. Pairwise non-decorative textbox overlap
5. Typography & chrome discipline (line_spacing, forbidden stars/slide numbers)
6. Native editability verification (editable text/shapes, chart xlsx ChartData)
7. Strict copy fidelity (when --source-copy manifest is supplied under strict policy)
8. Global title font-size consistency (H2 hard lock) + H1/H3–H5/Note soft scale advisory
9. OOXML package relationship integrity (no broken internal .rels targets)
10. Deck font inventory advisory (off-style typefaces)
11. Line ownership & connector Z-order advisories (orphan_rule_advisory / connector_zorder_advisory)
12. Text hygiene & duplicate overlay advisories (punctuation_spacing_advisory / unit_spacing_advisory / duplicate_textbox_advisory)
13. Icon budget advisory (icon_budget_advisory when > 8 icon-like shapes per slide)
"""

from __future__ import annotations

import argparse
from collections import Counter
import json
from pathlib import Path
import posixpath
import re
import sys
import xml.etree.ElementTree as ET
import zipfile

from pptx import Presentation
from pptx.oxml.ns import qn

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from pptx_core import get_heading_spec, normalize_copy_text
from style_loader import load_style

CJK_RE = re.compile(r"[\u4e00-\u9fff\u3400-\u4dbf\uf900-\ufaff]")
LATIN_RE = re.compile(r"[A-Za-z0-9]")
URL_EMAIL_RE = re.compile(r"https?://\S+|www\.\S+|\S+@\S+")
FULLWIDTH_PUNCT_ON_LATIN_RE = re.compile(r"[A-Za-z][：；，]|[A-Za-z]\s*……")
MISSING_COMMA_SPACE_RE = re.compile(r"[A-Za-z],[A-Za-z]")
UNIT_SPACING_RE = re.compile(
    r"(?<!\w)(\d[\d,\.]*)(\s*)(m²|㎡|sqm|km|kg|mm|cm|Years|years|Months|Hours|Days)(?![A-Za-z0-9_])"
)
FORBIDDEN_FONTS = {"SimSun", "宋体", "NSimSun", "新宋体"}

DECORATIVE_NAME_PREFIXES = ("card_bg_", "deco_", "bg_", "photo_", "logo_")
OWNED_RULE_PREFIXES = (
    "deco_divider_",
    "deco_spine_",
    "deco_rule_",
    "connector_",
    "line_",
    "border_",
    "rule_",
    "footer_",
    "header_",
)


def _bbox_gap(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> float:
    """Return Euclidean gap in inches between two (left, top, right, bottom) boxes (0 if overlapping)."""
    dx = max(0.0, max(a[0] - b[2], b[0] - a[2]))
    dy = max(0.0, max(a[1] - b[3], b[1] - a[3]))
    return (dx * dx + dy * dy) ** 0.5


def _check_ooxml_relationships(pptx_path: str, issues: list[dict], stats: dict) -> None:
    """Verify internal OOXML targets in presentation and slide .rels parts exist in the archive."""
    checked = 0
    with zipfile.ZipFile(pptx_path, "r") as zf:
        names = set(zf.namelist())
        rel_parts: list[tuple[int, str, str]] = []
        if "ppt/_rels/presentation.xml.rels" in names:
            rel_parts.append((0, "ppt/_rels/presentation.xml.rels", "ppt"))
        for entry in sorted(names):
            m = re.fullmatch(r"ppt/slides/_rels/slide(\d+)\.xml\.rels", entry)
            if m:
                rel_parts.append((int(m.group(1)), entry, "ppt/slides"))

        for slide_no, rel_path, base_dir in rel_parts:
            try:
                root = ET.fromstring(zf.read(rel_path))
            except ET.ParseError as exc:
                issues.append(
                    {
                        "slide": slide_no,
                        "rule": "broken_relationship",
                        "shape": rel_path,
                        "detail": f"Malformed .rels XML: {exc}",
                    }
                )
                continue
            for rel_el in root:
                if not rel_el.tag.endswith("Relationship"):
                    continue
                if rel_el.get("TargetMode") == "External":
                    continue
                target = (rel_el.get("Target") or "").strip()
                if not target or target.upper() == "NULL":
                    continue
                checked += 1
                resolved = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(base_dir, target))
                if resolved not in names:
                    rel_id = rel_el.get("Id") or rel_path
                    issues.append(
                        {
                            "slide": slide_no,
                            "rule": "broken_relationship",
                            "shape": rel_id,
                            "detail": f"Missing internal OOXML target '{resolved}' referenced by {rel_path}",
                        }
                    )
    stats["relationships_checked"] = checked


def _iter_shapes_with_bbox(shapes):
    for sh in shapes:
        yield sh
        if sh.shape_type == 6:
            yield from _iter_shapes_with_bbox(sh.shapes)


def _extract_box_font_sizes(tf) -> tuple[float | None, float | None]:
    """Return (primary_pt, secondary_pt) from the first two non-empty paragraphs of a textframe."""
    sizes: list[float | None] = []
    for p in tf.paragraphs:
        if not p.text or not p.text.strip():
            continue
        p_pt: float | None = None
        for r in p.runs:
            if not r.text or not r.text.strip():
                continue
            if r.font.size is not None:
                p_pt = float(r.font.size.pt)
                break
            rPr = r._r.find(qn("a:rPr"))
            if rPr is not None and rPr.get("sz"):
                try:
                    p_pt = int(rPr.get("sz")) / 100.0
                    break
                except ValueError:
                    pass
        if p_pt is None:
            pPr = p._p.pPr
            defRPr = pPr.find(qn("a:defRPr")) if pPr is not None else None
            if defRPr is not None and defRPr.get("sz"):
                try:
                    p_pt = int(defRPr.get("sz")) / 100.0
                except ValueError:
                    pass
        sizes.append(p_pt)
        if len(sizes) >= 2:
            break
    pri_pt = sizes[0] if len(sizes) >= 1 else None
    sec_pt = sizes[1] if len(sizes) >= 2 else None
    return pri_pt, sec_pt


def _heading_level_from_name(nm: str) -> str | None:
    if nm.startswith("title_h1"):
        return "h1"
    if nm.startswith("title_h3"):
        return "h3"
    if nm.startswith("title_h4"):
        return "h4"
    if nm.startswith("title_h5"):
        return "h5"
    if nm.startswith("note_") or nm == "footer_bar":
        return "note"
    return None


def _check_textframe_fonts(
    slide_idx: int,
    sh_name: str,
    tf,
    expected_latin: str,
    expected_cjk: str,
    issues: list[dict],
    fonts_used: set[str] | None = None,
) -> None:
    for p in tf.paragraphs:
        for r in p.runs:
            txt = r.text
            if not txt or not txt.strip():
                continue
            rPr = r._r.find(qn("a:rPr"))
            lat_el = rPr.find(qn("a:latin")) if rPr is not None else None
            ea_el = rPr.find(qn("a:ea")) if rPr is not None else None
            lat_tf = lat_el.get("typeface") if lat_el is not None else None
            ea_tf = ea_el.get("typeface") if ea_el is not None else None
            if fonts_used is not None:
                if lat_tf:
                    fonts_used.add(lat_tf)
                if ea_tf:
                    fonts_used.add(ea_tf)

            if CJK_RE.search(txt):
                if not ea_tf:
                    issues.append(
                        {"slide": slide_idx, "rule": "dual_font", "shape": sh_name, "detail": f"CJK run missing <a:ea>: '{txt[:20]}'"}
                    )
                elif ea_tf in FORBIDDEN_FONTS:
                    issues.append(
                        {"slide": slide_idx, "rule": "dual_font", "shape": sh_name, "detail": f"Forbidden CJK font '{ea_tf}' on '{txt[:20]}'"}
                    )
            if LATIN_RE.search(txt):
                if not lat_tf:
                    issues.append(
                        {"slide": slide_idx, "rule": "dual_font", "shape": sh_name, "detail": f"Latin run missing <a:latin>: '{txt[:20]}'"}
                    )
                elif lat_tf in FORBIDDEN_FONTS:
                    issues.append(
                        {"slide": slide_idx, "rule": "dual_font", "shape": sh_name, "detail": f"Forbidden Latin font '{lat_tf}' on '{txt[:20]}'"}
                    )


def audit_pptx(
    pptx_path: str,
    style: dict,
    lang_mode: str = "zh",
    source_copy_path: str | None = None,
    copy_policy: str = "strict",
) -> dict:
    prs = Presentation(pptx_path)
    sw = prs.slide_width.inches
    sh_h = prs.slide_height.inches
    latin_font = style["typography"]["latin_font"]
    cjk_font = style["typography"]["cjk_font"]
    logo_box = style["grid"]["logo_box"]
    logo_safe_right = logo_box["left"] + 2.20
    logo_safe_bottom = logo_box["top"] + logo_box["height"] + 0.14
    max_en_w = style["typography"]["bilingual_rules"]["max_en_body_width_in"]
    chrome = style["chrome"]

    issues: list[dict] = []
    warnings: list[dict] = []
    fonts_used: set[str] = set()
    title_main_records: list[tuple[int, str, float | None, float | None]] = []
    unit_spacing_seen: dict[str, dict[str, set[str]]] = {}
    max_icons_per_slide = 0
    stats = {
        "slides": len(prs.slides),
        "charts_verified": 0,
        "editable_nodes": 0,
        "relationships_checked": 0,
        "fonts_used": [],
        "max_icons_per_slide": 0,
    }

    _check_ooxml_relationships(pptx_path, issues, stats)

    output_slide_texts: dict[int, list[str]] = {}
    deck_text_joined: list[str] = []

    for s_idx, slide in enumerate(prs.slides, 1):
        slide_texts: list[str] = []
        tb_boxes: list[tuple[str, str, float, float, float, float]] = []
        has_logo = any(sh.name == "logo_brand" for sh in slide.shapes)
        non_bg_shapes = 0
        full_bleed_pics = 0
        slide_icon_count = 0
        top_level_boxes: list[tuple[int, str, int, tuple[float, float, float, float]]] = []

        for z_idx, sh in enumerate(slide.shapes):
            l = sh.left.inches
            t = sh.top.inches
            w = sh.width.inches
            h = sh.height.inches
            r = l + w
            b = t + h
            nm = sh.name or ""
            sh_type = int(sh.shape_type)

            if not nm.startswith("bg_") and not (sh_type == 13 and w > sw * 0.92 and h > sh_h * 0.92):
                non_bg_shapes += 1
                top_level_boxes.append((z_idx, nm, sh_type, (l, t, r, b)))
            if sh_type == 13 and w > sw * 0.92 and h > sh_h * 0.92:
                full_bleed_pics += 1
            if nm.lower().startswith(("icon_", "ico_")) or (
                sh_type == 13
                and nm != "logo_brand"
                and 0.12 <= w <= 0.75
                and 0.12 <= h <= 0.75
                and h > 0
                and 0.7 <= (w / h) <= 1.4
            ):
                slide_icon_count += 1

            # Rule 3: Canvas overflow (allow 0.02" float tolerance)
            if l < -0.02 or t < -0.02 or r > sw + 0.02 or b > sh_h + 0.02:
                issues.append(
                    {
                        "slide": s_idx,
                        "rule": "canvas_overflow",
                        "shape": nm,
                        "detail": f"Bounds ({l:.2f},{t:.2f})-({r:.2f},{b:.2f}) exceed {sw:.3f}x{sh_h:.3f}",
                    }
                )

            # Rule 6: Chart editability
            if sh.has_chart:
                try:
                    xlsx_part = sh.chart.part.chart_workbook.xlsx_part
                    if xlsx_part is None:
                        issues.append({"slide": s_idx, "rule": "native_editability", "shape": nm, "detail": "Chart missing embedded xlsx workbook"})
                    else:
                        stats["charts_verified"] += 1
                except Exception as exc:
                    issues.append({"slide": s_idx, "rule": "native_editability", "shape": nm, "detail": f"Chart inspection failed: {exc}"})

        for sh in _iter_shapes_with_bbox(slide.shapes):
            nm = sh.name or ""
            if nm.startswith("node_"):
                stats["editable_nodes"] += 1

            if sh.has_table:
                for row in sh.table.rows:
                    for cell in row.cells:
                        _check_textframe_fonts(s_idx, nm, cell.text_frame, latin_font, cjk_font, issues, fonts_used)
                        ct = normalize_copy_text(cell.text_frame.text)
                        if ct:
                            slide_texts.append(ct)
                continue

            if not sh.has_text_frame:
                continue

            tf = sh.text_frame
            raw_txt = tf.text
            norm_txt = normalize_copy_text(raw_txt)
            if norm_txt:
                slide_texts.append(norm_txt)

            _check_textframe_fonts(s_idx, nm, tf, latin_font, cjk_font, issues, fonts_used)

            if not norm_txt:
                continue

            # Rule 12: Punctuation & unit spacing advisories
            sanitized_txt = URL_EMAIL_RE.sub("", raw_txt)
            if FULLWIDTH_PUNCT_ON_LATIN_RE.search(sanitized_txt) or MISSING_COMMA_SPACE_RE.search(sanitized_txt):
                warnings.append(
                    {
                        "slide": s_idx,
                        "rule": "punctuation_spacing_advisory",
                        "shape": nm,
                        "detail": f"Mixed full-width punctuation or missing space after English comma: '{norm_txt[:40]}'",
                    }
                )
            for um in UNIT_SPACING_RE.finditer(sanitized_txt):
                u_key = um.group(3).lower()
                bucket = unit_spacing_seen.setdefault(u_key, {"spaced": set(), "tight": set()})
                sample = um.group(0)
                if um.group(2):
                    bucket["spaced"].add(sample)
                else:
                    bucket["tight"].add(sample)

            pri_pt, sec_pt = _extract_box_font_sizes(tf)
            if nm == "title_main" or nm.startswith("title_h2"):
                title_main_records.append((s_idx, nm, pri_pt, sec_pt))
            else:
                soft_lvl = _heading_level_from_name(nm)
                if soft_lvl is not None:
                    exp_spec = get_heading_spec(style, soft_lvl, lang_mode)
                    exp_pri = exp_spec["primary_pt"]
                    exp_sec = exp_spec["secondary_pt"]
                    pri_ok = (
                        pri_pt is None
                        or abs(pri_pt - exp_pri) <= 0.2
                        or (nm == "footer_bar" and abs(pri_pt - 6.5) <= 0.2)
                    )
                    sec_ok = (
                        lang_mode not in ("en-zh", "zh-en")
                        or exp_sec is None
                        or sec_pt is None
                        or abs(sec_pt - exp_sec) <= 0.2
                    )
                    if not pri_ok or not sec_ok:
                        warnings.append(
                            {
                                "slide": s_idx,
                                "rule": "heading_scale_advisory",
                                "shape": nm,
                                "detail": f"{soft_lvl.upper()} size ({pri_pt}, {sec_pt})pt deviates from style spec ({exp_pri}, {exp_sec})pt",
                            }
                        )

            l = sh.left.inches
            t = sh.top.inches
            w = sh.width.inches
            h = sh.height.inches
            r = l + w
            b = t + h

            # Rule 2: Logo safe-zone conflict (when logo is present on slide)
            if has_logo and nm != "logo_brand" and not nm.startswith(("bg_", "deco_")):
                if l < logo_safe_right and t < logo_safe_bottom:
                    issues.append(
                        {
                            "slide": s_idx,
                            "rule": "logo_clearance",
                            "shape": nm,
                            "detail": f"Text box at ({l:.2f},{t:.2f}) enters logo clearance ({logo_safe_right:.2f},{logo_safe_bottom:.2f}): '{norm_txt[:24]}'",
                        }
                    )

            # Rule 5: Typography & Chrome discipline
            if lang_mode in ("en-zh", "zh-en"):
                for p in tf.paragraphs:
                    if p.text.strip() and p.line_spacing is not None and abs(float(p.line_spacing) - 1.0) > 0.05:
                        issues.append(
                            {
                                "slide": s_idx,
                                "rule": "bilingual_line_spacing",
                                "shape": nm,
                                "detail": f"line_spacing={p.line_spacing} != 1.0 on '{p.text.strip()[:24]}'",
                            }
                        )
            if chrome.get("strip_decorative_stars", True) and "★" in raw_txt:
                issues.append({"slide": s_idx, "rule": "chrome_star", "shape": nm, "detail": "Residual decorative star symbol"})
            if chrome.get("show_slide_number", False) is False:
                if re.fullmatch(r"\d{1,2}", norm_txt) and t > sh_h - 0.7 and l > sw - 1.5:
                    issues.append({"slide": s_idx, "rule": "chrome_slide_number", "shape": nm, "detail": f"Residual bottom-right slide number '{norm_txt}'"})

            # Skip decorative/container shapes when checking pairwise textbox collisions
            if sh in slide.shapes and not nm.startswith(DECORATIVE_NAME_PREFIXES):
                tb_boxes.append((nm, norm_txt, l, t, r, b))

        # Rule 4: Pairwise textbox overlap & Rule 12 duplicate overlay advisory
        for i in range(len(tb_boxes)):
            for j in range(i + 1, len(tb_boxes)):
                n1, t1, l1, top1, r1, b1 = tb_boxes[i]
                n2, t2, l2, top2, r2, b2 = tb_boxes[j]
                if (
                    t1
                    and t1 == t2
                    and abs(l1 - l2) <= 0.05
                    and abs(top1 - top2) <= 0.05
                    and abs(r1 - r2) <= 0.08
                    and abs(b1 - b2) <= 0.08
                ):
                    warnings.append(
                        {
                            "slide": s_idx,
                            "rule": "duplicate_textbox_advisory",
                            "shape": f"{n1} <-> {n2}",
                            "detail": f"Nearly identical overlapping duplicate textboxes: '{t1[:32]}'",
                        }
                    )
                ox = min(r1, r2) - max(l1, l2)
                oy = min(b1, b2) - max(top1, top2)
                if ox > 0.04 and oy > 0.04:
                    issues.append(
                        {
                            "slide": s_idx,
                            "rule": "textbox_overlap",
                            "shape": f"{n1} <-> {n2}",
                            "detail": f"Overlap {ox:.2f}\"x{oy:.2f}\" ('{t1[:16]}' vs '{t2[:16]}')",
                        }
                    )

        # Rule 6: Non-cover single full-slide raster image with zero editable elements
        if 1 < s_idx < len(prs.slides) and full_bleed_pics >= 1 and non_bg_shapes == 0:
            issues.append(
                {
                    "slide": s_idx,
                    "rule": "native_editability",
                    "shape": "slide",
                    "detail": "Middle slide contains only full-bleed raster image without editable native elements",
                }
            )

        # Rule 11: Line ownership & connector Z-order advisories
        node_boxes = [(z, nm, box) for z, nm, _, box in top_level_boxes if nm.startswith("node_")]
        for z_idx, nm, sh_type, box in top_level_boxes:
            w = box[2] - box[0]
            h = box[3] - box[1]
            is_rule = sh_type == 9 or (w <= 0.04 and h >= 0.3) or (h <= 0.04 and w >= 0.3)
            if is_rule and not nm.startswith(OWNED_RULE_PREFIXES):
                others = [o_box for o_z, _, _, o_box in top_level_boxes if o_z != z_idx]
                if not others or min(_bbox_gap(box, o_box) for o_box in others) > 0.25:
                    warnings.append(
                        {
                            "slide": s_idx,
                            "rule": "orphan_rule_advisory",
                            "shape": nm or f"shape@{z_idx}",
                            "detail": f"Unowned floating rule/line at ({box[0]:.2f},{box[1]:.2f}) >0.25\" from other shapes",
                        }
                    )
            if nm.startswith("connector_"):
                for n_z, n_nm, n_box in node_boxes:
                    if z_idx > n_z and _bbox_gap(box, n_box) == 0.0:
                        warnings.append(
                            {
                                "slide": s_idx,
                                "rule": "connector_zorder_advisory",
                                "shape": nm,
                                "detail": f"Connector '{nm}' (z={z_idx}) drawn above '{n_nm}' (z={n_z}); draw connectors before nodes",
                            }
                        )
                        break

        # Rule 13: Icon budget advisory
        max_icons_per_slide = max(max_icons_per_slide, slide_icon_count)
        if slide_icon_count > 8:
            warnings.append(
                {
                    "slide": s_idx,
                    "rule": "icon_budget_advisory",
                    "shape": "slide",
                    "detail": f"Slide contains {slide_icon_count} icon-like shapes (recommended <= 8 per slide, 0 on KPI numbers)",
                }
            )

        output_slide_texts[s_idx] = slide_texts
        deck_text_joined.append(" ".join(slide_texts))

    stats["max_icons_per_slide"] = max_icons_per_slide

    # Rule 12: Deck-wide unit spacing consistency advisory
    for u_key, variants in sorted(unit_spacing_seen.items()):
        if variants["spaced"] and variants["tight"]:
            s_ex = sorted(variants["spaced"])[0]
            t_ex = sorted(variants["tight"])[0]
            warnings.append(
                {
                    "slide": 0,
                    "rule": "unit_spacing_advisory",
                    "shape": "deck",
                    "detail": f"Inconsistent spacing before unit '{u_key}': '{s_ex}' vs '{t_ex}'",
                }
            )

    # Rule 10: Deck font inventory advisory
    stats["fonts_used"] = sorted(fonts_used)
    for tf_name in stats["fonts_used"]:
        if tf_name not in (latin_font, cjk_font) and tf_name not in FORBIDDEN_FONTS:
            warnings.append(
                {
                    "slide": 0,
                    "rule": "font_inventory_advisory",
                    "shape": "deck",
                    "detail": f"Off-style typeface used: '{tf_name}' (expected latin='{latin_font}', cjk='{cjk_font}')",
                }
            )

    # Rule 8: Global H2 title font-size consistency (hard lock)
    exp_h2 = get_heading_spec(style, "h2", lang_mode)
    exp_h2_pri = exp_h2["primary_pt"]
    exp_h2_sec = exp_h2["secondary_pt"]
    flagged_h2: set[tuple[int, str]] = set()
    for s_idx, nm, pri_pt, sec_pt in title_main_records:
        pri_bad = pri_pt is not None and abs(pri_pt - exp_h2_pri) > 0.2
        sec_bad = (
            lang_mode in ("en-zh", "zh-en")
            and exp_h2_sec is not None
            and sec_pt is not None
            and abs(sec_pt - exp_h2_sec) > 0.2
        )
        if pri_bad or sec_bad:
            issues.append(
                {
                    "slide": s_idx,
                    "rule": "heading_size_consistency",
                    "shape": nm,
                    "detail": f"H2 title font size ({pri_pt}, {sec_pt})pt deviates from locked style H2 ({exp_h2_pri}, {exp_h2_sec})pt",
                }
            )
            flagged_h2.add((s_idx, nm))

    if len(title_main_records) >= 2:
        pri_vals = [round(p, 1) for _, _, p, _ in title_main_records if p is not None]
        sec_vals = [round(s, 1) for _, _, _, s in title_main_records if s is not None]
        modal_pri = Counter(pri_vals).most_common(1)[0][0] if pri_vals else None
        modal_sec = Counter(sec_vals).most_common(1)[0][0] if sec_vals else None
        for s_idx, nm, pri_pt, sec_pt in title_main_records:
            if (s_idx, nm) in flagged_h2:
                continue
            drift_pri = modal_pri is not None and pri_pt is not None and abs(pri_pt - modal_pri) > 0.2
            drift_sec = modal_sec is not None and sec_pt is not None and abs(sec_pt - modal_sec) > 0.2
            if drift_pri or drift_sec:
                issues.append(
                    {
                        "slide": s_idx,
                        "rule": "heading_size_consistency",
                        "shape": nm,
                        "detail": f"H2 title size ({pri_pt}, {sec_pt})pt drifts from deck modal ({modal_pri}, {modal_sec})pt",
                    }
                )
                flagged_h2.add((s_idx, nm))

    stats["title_main_sizes"] = sorted(
        {
            (round(p, 1) if p is not None else None, round(s, 1) if s is not None else None)
            for _, _, p, s in title_main_records
        },
        key=lambda x: (-1.0 if x[0] is None else x[0], -1.0 if x[1] is None else x[1]),
    )

    # Rule 7: Strict copy fidelity check
    if source_copy_path and copy_policy == "strict":
        with open(source_copy_path, "r", encoding="utf-8") as fh:
            manifest = json.load(fh)
        ignored = set(normalize_copy_text(x) for x in manifest.get("ignored_units", []))
        all_out_compact = re.sub(r"\s+", "", " ".join(deck_text_joined))

        for entry in manifest.get("slides", []):
            s_no = entry.get("slide")
            out_slide_compact = re.sub(r"\s+", "", " ".join(output_slide_texts.get(s_no, [])))
            for raw_unit in entry.get("texts", []):
                unit = normalize_copy_text(raw_unit)
                if not unit or unit in ignored:
                    continue
                unit_compact = re.sub(r"\s+", "", unit)
                if unit_compact not in out_slide_compact and unit_compact not in all_out_compact:
                    issues.append(
                        {
                            "slide": s_no,
                            "rule": "strict_copy_fidelity",
                            "shape": "manifest",
                            "detail": f"Missing source text in output: '{unit[:50]}'",
                        }
                    )

        # Reverse check: catch unauthorized newly invented copy
        all_src_compact = re.sub(
            r"\s+",
            "",
            " ".join(
                normalize_copy_text(t)
                for e in manifest.get("slides", [])
                for t in e.get("texts", [])
            ),
        )
        allowed_extra = set(normalize_copy_text(x) for x in manifest.get("allowed_extra_units", []))
        for s_no, texts in output_slide_texts.items():
            for t in texts:
                if t in allowed_extra:
                    continue
                t_compact = re.sub(r"\s+", "", t)
                if len(t_compact) >= 2 and t_compact not in all_src_compact:
                    issues.append(
                        {
                            "slide": s_no,
                            "rule": "strict_copy_fidelity",
                            "shape": "output_text",
                            "detail": f"Unauthorized added/altered text: '{t[:50]}'",
                        }
                    )

    by_rule: dict[str, int] = {}
    for iss in issues:
        by_rule[iss["rule"]] = by_rule.get(iss["rule"], 0) + 1

    warn_by_rule: dict[str, int] = {}
    for w_iss in warnings:
        warn_by_rule[w_iss["rule"]] = warn_by_rule.get(w_iss["rule"], 0) + 1

    return {
        "status": "PASS" if not issues else "FAIL",
        "pptx": str(pptx_path),
        "style_id": style["id"],
        "copy_policy": copy_policy,
        "total_violations": len(issues),
        "violations_by_rule": by_rule,
        "total_warnings": len(warnings),
        "warnings_by_rule": warn_by_rule,
        "stats": stats,
        "violations": issues,
        "warnings": warnings,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="PPT Design Studio automated 8-rule QA auditor")
    parser.add_argument("--pptx", required=True, help="Target .pptx file path")
    parser.add_argument("--style", required=True, help="Style ID or path to style .json")
    parser.add_argument("--lang-mode", default="zh", choices=["zh", "en", "en-zh", "zh-en"])
    parser.add_argument("--source-copy", default=None, help="Optional source copy manifest .json for strict copy fidelity")
    parser.add_argument("--copy-policy", default="strict", choices=["strict", "split_ok", "rewrite_ok"])
    parser.add_argument("--out-json", default=None, help="Write JSON audit report to file")
    args = parser.parse_args()

    style = load_style(args.style)
    report = audit_pptx(
        args.pptx,
        style,
        lang_mode=args.lang_mode,
        source_copy_path=args.source_copy,
        copy_policy=args.copy_policy,
    )

    if args.out_json:
        op = Path(args.out_json)
        op.parent.mkdir(parents=True, exist_ok=True)
        with op.open("w", encoding="utf-8") as fh:
            json.dump(report, fh, ensure_ascii=False, indent=2)

    print(
        json.dumps(
            {
                "status": report["status"],
                "total_violations": report["total_violations"],
                "violations_by_rule": report["violations_by_rule"],
                "total_warnings": report["total_warnings"],
                "warnings_by_rule": report["warnings_by_rule"],
                "stats": report["stats"],
                "sample_violations": report["violations"][:15],
                "sample_warnings": report["warnings"][:15],
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0 if report["status"] == "PASS" else 1


if __name__ == "__main__":
    raise SystemExit(main())
