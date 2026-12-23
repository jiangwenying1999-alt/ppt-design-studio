#!/usr/bin/env python3
"""
Mode B++ Zero-Loss In-Place Icon Audit & Replacement CLI (`patch_icons_inplace.py`).

Surgically audits or replaces ONLY icon images inside large/video/animated `.pptx`
files via streaming `zipfile` + `lxml.etree` patching—preserving 100% of textboxes,
fonts, layouts, photos, logos, QR codes, videos, and animations byte-for-byte.

Usage:
  1) Audit icons with spatial nearest-text context:
     python patch_icons_inplace.py --audit deck.pptx --out-json audit.json
  2) Apply Phosphor/Tabler/Lucide/IconPark plan (safe copy by default):
     python patch_icons_inplace.py --apply deck.pptx --plan plan.json
  3) Apply in-place after read-only PowerPoint COM verification:
     python patch_icons_inplace.py --apply deck.pptx --plan plan.json --in-place --verify-slides 2,8
"""

from __future__ import annotations

import argparse
import io
import json
import os
from pathlib import Path
import re
import sys
import zipfile

from lxml import etree
from PIL import Image

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from icons import DEFAULT_ICON_LIBRARY, _resolve_icon_spec, prefetch_icons, render_icon_png

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
REL_IMAGE_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
EMU = 914400.0

EXCLUDED_EXACT_NAMES = {"logo", "logo_brand", "glow", "deco_glow", "qr"}
EXCLUDED_PREFIXES = ("photo_", "plan_", "bg_")


def _is_protected_shape(name: str, w_in: float, h_in: float) -> bool:
    low = name.strip().lower()
    if low in EXCLUDED_EXACT_NAMES or any(low.startswith(p) for p in EXCLUDED_PREFIXES):
        return True
    if "icon" in low or "ico" in low:
        return False
    # Candidate heuristic: roughly square icon within <= 0.90"
    if w_in <= 0.90 and h_in <= 0.90 and 0.6 <= (w_in / max(h_in, 0.01)) <= 1.6:
        return False
    return True


def _detect_dominant_hex(raw_bytes: bytes) -> str:
    try:
        im = Image.open(io.BytesIO(raw_bytes)).convert("RGBA")
        px = [p for p in im.getdata() if p[3] > 128]
        if not px:
            return "EMPTY"
        r = sum(p[0] for p in px) // len(px)
        g = sum(p[1] for p in px) // len(px)
        b = sum(p[2] for p in px) // len(px)
        return f"#{r:02X}{g:02X}{b:02X}"
    except Exception:
        return "ERR"


def _shape_xywh_in(el: etree._Element) -> tuple[float, float, float, float]:
    xfrm = el.find(f".//{{{NS_A}}}xfrm")
    if xfrm is None:
        return (0.0, 0.0, 0.0, 0.0)
    off = xfrm.find(f"{{{NS_A}}}off")
    ext = xfrm.find(f"{{{NS_A}}}ext")
    if off is None or ext is None:
        return (0.0, 0.0, 0.0, 0.0)
    return (
        int(off.get("x", "0")) / EMU,
        int(off.get("y", "0")) / EMU,
        int(ext.get("cx", "0")) / EMU,
        int(ext.get("cy", "0")) / EMU,
    )


def audit_pptx_icons(pptx_path: Path) -> list[dict]:
    """Scan all slides read-only and return candidate icons bound to spatially nearest text."""
    records: list[dict] = []
    media_color_cache: dict[str, str] = {}

    with zipfile.ZipFile(pptx_path, "r") as z:
        slide_files = sorted(
            [n for n in z.namelist() if n.startswith("ppt/slides/slide") and n.endswith(".xml")],
            key=lambda s: int(s.split("slide")[-1].split(".")[0]),
        )
        for sf in slide_files:
            snum = int(sf.split("slide")[-1].split(".")[0])
            rels_path = f"ppt/slides/_rels/slide{snum}.xml.rels"
            rels_map: dict[str, str] = {}
            if rels_path in z.namelist():
                r_root = etree.fromstring(z.read(rels_path))
                rels_map = {el.get("Id", ""): el.get("Target", "") for el in r_root}

            s_root = etree.fromstring(z.read(sf))

            # Gather all non-empty textboxes for nearest-text binding
            tboxes: list[tuple[float, float, float, float, str]] = []
            for sp in s_root.findall(f".//{{{NS_P}}}sp"):
                txts = []
                for p in sp.findall(f".//{{{NS_A}}}p"):
                    line = "".join(t.text for t in p.findall(f".//{{{NS_A}}}t") if t.text).strip()
                    if line:
                        txts.append(line)
                if not txts:
                    continue
                x, y, w, h = _shape_xywh_in(sp)
                tboxes.append((x, y, w, h, " / ".join(txts)[:72]))

            seen_counts: dict[str, int] = {}
            for pic in s_root.findall(f".//{{{NS_P}}}pic"):
                nv = pic.find(f".//{{{NS_P}}}cNvPr")
                name = nv.get("name", "") if nv is not None else ""
                occ = seen_counts.get(name, 0)
                seen_counts[name] = occ + 1

                x, y, w, h = _shape_xywh_in(pic)
                if _is_protected_shape(name, w, h):
                    continue

                blip = pic.find(f".//{{{NS_A}}}blip")
                if blip is None:
                    continue
                rid = blip.get(f"{{{NS_R}}}embed", "")
                tgt = rels_map.get(rid, "")
                if not tgt.startswith("../media/"):
                    continue

                media_inner = "ppt/" + tgt.replace("../", "")
                if media_inner not in media_color_cache and media_inner in z.namelist():
                    media_color_cache[media_inner] = _detect_dominant_hex(z.read(media_inner))
                col = media_color_cache.get(media_inner, "UNKNOWN")

                near_txt = ""
                if tboxes:
                    cx, cy = x + w / 2.0, y + h / 2.0
                    near_tb = min(
                        tboxes,
                        key=lambda tb: abs((tb[1] + tb[3] / 2.0) - cy) + 0.35 * abs(tb[0] - cx),
                    )
                    near_txt = near_tb[4]

                records.append(
                    {
                        "slide": snum,
                        "name": name,
                        "occurrence": occ,
                        "x": round(x, 2),
                        "y": round(y, 2),
                        "w": round(w, 2),
                        "h": round(h, 2),
                        "color": col,
                        "rid": rid,
                        "target_media": tgt,
                        "near_text": near_txt,
                    }
                )
    return records


def _next_rid(rels_root: etree._Element) -> str:
    used = {
        int(el.get("Id", "")[3:])
        for el in rels_root
        if el.get("Id", "").startswith("rId") and el.get("Id", "")[3:].isdigit()
    }
    n = 1
    while n in used:
        n += 1
    return f"rId{n}"


def _verify_via_com(pptx_path: Path, verify_slides: list[int], verify_dir: Path | None) -> int:
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    app = win32com.client.DispatchEx("PowerPoint.Application")
    app.Visible = 1
    app.DisplayAlerts = 0
    try:
        prs = app.Presentations.Open(str(pptx_path), ReadOnly=True, Untitled=False, WithWindow=False)
        slide_count = prs.Slides.Count
        if verify_slides and verify_dir is not None:
            verify_dir.mkdir(parents=True, exist_ok=True)
            for s in verify_slides:
                if 1 <= s <= slide_count:
                    prs.Slides(s).Export(str(verify_dir / f"slide_{s:02d}.png"), "PNG", 1280, 720)
        prs.Close()
        return slide_count
    finally:
        app.Quit()
        pythoncom.CoUninitialize()


def apply_icon_plan(
    pptx_path: Path,
    plan_entries: list[dict],
    output_path: Path | None = None,
    in_place: bool = False,
    default_library: str = DEFAULT_ICON_LIBRARY,
    verify_slides: list[int] | None = None,
    verify_dir: Path | None = None,
) -> Path:
    """
    Patch specified icon shapes inside `pptx_path` without re-saving slides via python-pptx.
    Each plan entry needs: `slide`, `name`, `icon` (or `slug`), optional `occurrence` (default 0) and `color` (default `#2E96D8`).
    """
    icon_plan: dict[tuple[int, str, int], tuple[str, str]] = {}
    for entry in plan_entries:
        snum = int(entry["slide"])
        nm = str(entry["name"])
        occ = int(entry.get("occurrence", 0))
        ico = str(entry.get("icon") or entry.get("slug"))
        col = str(entry.get("color", "#2E96D8"))
        icon_plan[(snum, nm, occ)] = (ico, col)

    if not icon_plan:
        raise ValueError("Empty icon replacement plan.")

    unique_pairs = sorted(set(icon_plan.values()))
    prefetch_icons([ico for ico, _ in unique_pairs], library=default_library)

    pair_to_bytes: dict[tuple[str, str], bytes] = {}
    pair_to_media: dict[tuple[str, str], str] = {}
    for ico, col in unique_pairs:
        prefix, slug, _ = _resolve_icon_spec(ico, library=default_library)
        hex_clean = col.strip().lstrip("#").upper()
        safe_slug = re.sub(r"[^A-Za-z0-9_-]", "_", slug)
        safe_pref = re.sub(r"[^A-Za-z0-9_-]", "_", prefix)
        pair_to_bytes[(ico, col)] = render_icon_png(ico, color_hex=f"#{hex_clean}", size_px=256, library=default_library)
        pair_to_media[(ico, col)] = f"ppt/media/patched_icon_{safe_pref}_{safe_slug}_{hex_clean}.png"

    slides_to_patch = sorted({k[0] for k in icon_plan})
    patched_hits = set()
    modified_slides: dict[str, bytes] = {}
    modified_rels: dict[str, bytes] = {}

    if in_place:
        final_dest = pptx_path
        stage_dest = pptx_path.with_name(f"{pptx_path.stem}.patch_tmp{pptx_path.suffix}")
    else:
        final_dest = output_path or pptx_path.with_name(f"{pptx_path.stem}_icons_patched{pptx_path.suffix}")
        stage_dest = final_dest

    with zipfile.ZipFile(pptx_path, "r") as zin:
        existing_names = {info.filename for info in zin.infolist()}

        for snum in slides_to_patch:
            slide_member = f"ppt/slides/slide{snum}.xml"
            rels_member = f"ppt/slides/_rels/slide{snum}.xml.rels"
            s_root = etree.fromstring(zin.read(slide_member))
            r_root = etree.fromstring(zin.read(rels_member))

            target_to_rid: dict[str, str] = {
                rel.get("Target", ""): rel.get("Id", "") for rel in r_root
            }

            seen_counts: dict[str, int] = {}
            for pic in s_root.findall(f".//{{{NS_P}}}pic"):
                nv = pic.find(f".//{{{NS_P}}}cNvPr")
                name = nv.get("name", "") if nv is not None else ""
                occ = seen_counts.get(name, 0)
                seen_counts[name] = occ + 1

                key = (snum, name, occ)
                if key not in icon_plan:
                    continue

                pair = icon_plan[key]
                rel_target = "../" + pair_to_media[pair].replace("ppt/", "")
                if rel_target not in target_to_rid:
                    rid = _next_rid(r_root)
                    rel_el = etree.SubElement(r_root, f"{{{NS_REL}}}Relationship")
                    rel_el.set("Id", rid)
                    rel_el.set("Type", REL_IMAGE_TYPE)
                    rel_el.set("Target", rel_target)
                    target_to_rid[rel_target] = rid

                blip = pic.find(f".//{{{NS_A}}}blip")
                if blip is None:
                    raise RuntimeError(f"Missing <a:blip> on icon shape {key}")
                blip.set(f"{{{NS_R}}}embed", target_to_rid[rel_target])
                patched_hits.add(key)

            modified_slides[slide_member] = etree.tostring(
                s_root, xml_declaration=True, encoding="UTF-8", standalone=True
            )
            modified_rels[rels_member] = etree.tostring(
                r_root, xml_declaration=True, encoding="UTF-8", standalone=True
            )

        missing_hits = set(icon_plan.keys()) - patched_hits
        if missing_hits:
            raise RuntimeError(f"Unmatched plan targets in {pptx_path.name}: {sorted(missing_hits)}")

        if stage_dest.exists():
            stage_dest.unlink()

        with zipfile.ZipFile(stage_dest, "w") as zout:
            for info in zin.infolist():
                fn = info.filename
                if fn in modified_slides:
                    zout.writestr(fn, modified_slides[fn], compress_type=zipfile.ZIP_DEFLATED)
                elif fn in modified_rels:
                    zout.writestr(fn, modified_rels[fn], compress_type=zipfile.ZIP_DEFLATED)
                else:
                    new_info = zipfile.ZipInfo(filename=info.filename, date_time=info.date_time)
                    new_info.compress_type = info.compress_type
                    new_info.external_attr = info.external_attr
                    zout.writestr(new_info, zin.read(fn))

            added_media = set()
            for pair, media_path in pair_to_media.items():
                if media_path not in existing_names and media_path not in added_media:
                    zout.writestr(media_path, pair_to_bytes[pair], compress_type=zipfile.ZIP_STORED)
                    added_media.add(media_path)

    if in_place or verify_slides:
        try:
            _verify_via_com(stage_dest, verify_slides or [], verify_dir)
        except Exception as exc:
            print(f"[patch_icons_inplace] Warning: COM verification skipped/failed: {exc}", file=sys.stderr)
            if in_place:
                raise

    if in_place:
        try:
            os.replace(stage_dest, final_dest)
        except PermissionError as exc:
            raise RuntimeError(f"FILE_LOCKED: Please close '{final_dest}' in PowerPoint/WPS and retry.") from exc

    return final_dest


def main() -> None:
    parser = argparse.ArgumentParser(description="Audit or replace PPTX icons losslessly via ZIP + lxml.")
    parser.add_argument("--audit", help="Path to PPTX for read-only icon inventory")
    parser.add_argument("--out-json", help="Optional JSON output path for --audit")
    parser.add_argument("--apply", help="Path to source PPTX to patch icons")
    parser.add_argument("--plan", help="JSON file of icon mappings [{slide, name, occurrence?, icon, color?}]")
    parser.add_argument("--output", help="Output PPTX path (default: <stem>_icons_patched.pptx)")
    parser.add_argument("--in-place", action="store_true", help="Atomically overwrite source after read-only COM verify")
    parser.add_argument("--library", default=DEFAULT_ICON_LIBRARY, help="Default Iconify library (default: ph)")
    parser.add_argument("--verify-slides", default="", help="Comma-separated slide numbers to export PNGs after patching")
    parser.add_argument("--verify-dir", help="Directory for exported verification PNGs")
    args = parser.parse_args()

    if args.audit:
        recs = audit_pptx_icons(Path(args.audit))
        if args.out_json:
            p = Path(args.out_json)
            p.parent.mkdir(parents=True, exist_ok=True)
            p.write_text(json.dumps(recs, ensure_ascii=False, indent=2), encoding="utf-8")
        print(json.dumps({"total_icons": len(recs), "icons": recs}, ensure_ascii=False, indent=2))
        return

    if args.apply:
        if not args.plan:
            parser.error("--apply requires --plan <plan.json>")
        plan_entries = json.loads(Path(args.plan).read_text(encoding="utf-8"))
        v_slides = [int(x.strip()) for x in args.verify_slides.split(",") if x.strip()]
        out_p = apply_icon_plan(
            Path(args.apply),
            plan_entries,
            output_path=Path(args.output) if args.output else None,
            in_place=args.in_place,
            default_library=args.library,
            verify_slides=v_slides,
            verify_dir=Path(args.verify_dir) if args.verify_dir else None,
        )
        print(json.dumps({"status": "OK", "output": str(out_p), "patched_count": len(plan_entries)}, ensure_ascii=False))
        return

    parser.print_help()


if __name__ == "__main__":
    main()
