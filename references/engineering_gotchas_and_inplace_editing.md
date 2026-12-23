# Engineering Gotchas, OOXML Traps & In-Place Co-Editing

Battle-tested OOXML, `python-pptx`, PowerPoint COM, and large-deck protocols. Load before executing **Mode B+**, **Mode B++**, or debugging rendering/audit failures.

---

## 1. Mode B+: In-Place Co-Editing of User-Modified Decks

When modifying specific slides of an active deck the user has already touched in PowerPoint/WPS:
1. **Inspect the LIVE file first**: Sort `.pptx` files by `LastWriteTime` and inspect actual slide order, replaced photos, user-pasted logos, and user-edited header groups. Never blindly regenerate from an older source file.
2. **Preserve untouched slides byte-for-byte**:
   - Back up the target file to `scratch/` before modifying.
   - Mutate only target slide indices; keep preserved background glows and user header groups intact.
   - Always pass `--fit-slides <changed_indices> --assert-safe-mutation` to `com_fit_and_render.py`.
3. **XML Element-Identity Tracking (Critical `python-pptx` Trap)**: Track preserved shapes by `preserved_els = {sh._element for sh in preserved}`, **NEVER** by `id(sh)` (`python-pptx` allocates new wrapper objects on every iteration).
4. **Re-ordering preserved headers**: Verify `sh._element.getparent() is sp_tree` before moving `sh._element` to the end of `sp_tree`.
5. **File Lock Handling**: Write to a temp file, then `shutil.copy2(tmp, target)`. On `PermissionError`, report `FILE_LOCKED` and ask the user to close PowerPoint/WPS rather than creating silent duplicates.

---

## 2. Mode B++: Large-Deck (`500MB+`) Zero-Loss ZIP + `lxml` Icon Patching

For `500MB+` decks containing videos, animations, or manual edits, **never re-save via `python-pptx`**—use `scripts/patch_icons_inplace.py`:
1. **Preserve Namespaces with `lxml.etree`**: Standard-library `xml.etree.ElementTree` strips unused prefixes (`xmlns:p14`, `xmlns:mc`) referenced by `mc:Ignorable`, triggering PowerPoint repair prompts. Always serialize `slideXX.xml` and `.rels` with `lxml.etree`.
2. **Stream ZIP & Deduplicate Media**: Preserve original `compress_type` (`ZIP_STORED` for `.mp4`/`.jpeg`/`.png`) and check `existing_names` before writing `ppt/media/patched_icon_*.png`.
3. **Per-Shape `rId` & Protected Blacklist**: Allocate a fresh unique `rId` per shape when shapes share an old `rId`. Strictly protect `Logo`, `logo_brand`, `Glow`, `deco_glow`, `QR`, `photo_*`, and `Plan_*`.
4. **Spatial Nearest-Text Binding**: `--audit` binds each icon to its spatially nearest textbox so manual card swaps in PowerPoint follow visual reality rather than stale XML order.
5. **Batch Fetch & Atomic Swap**: Fetch icons in chunks of 40 via `icons.prefetch_icons` (prevents HTTP 429). Default `--apply` writes `<stem>_icons_patched.pptx`; use `--in-place` only after read-only COM verification succeeds before `os.replace()`.

---

## 3. Modern Office SVG (`<asvg:svgBlip>`) Cloning

- User-pasted vector logos often store content in `<asvg:svgBlip r:embed="rIdX"/>` with no fallback PNG; accessing `sh.image.blob` raises `ValueError: no embedded image`.
- Always clone via `pptx_core.clone_picture_or_svg_to_slide(src_slide, src_shape, dst_slide, new_name)` to deep-copy `<p:pic>` and rebind `<asvg:svgBlip>` / `<a:blip>` relationships cleanly.

---

## 4. OOXML & Visual Rendering Traps

| Area | Trap | Verified Fix |
| :--- | :--- | :--- |
| **`Presentation` type check** | `pptx.Presentation` is a factory function (`isinstance(x, Presentation)` raises `TypeError`) | Test `isinstance(x, (str, Path))` before calling `Presentation(str(x))`. |
| **Hidden AutoShape drop shadows** | Removing `<a:effectLst>` alone still inherits theme shadow via `<p:style><a:effectRef idx="2"/>` | Set `shape.shadow.inherit = False`, insert empty `<a:effectLst/>` before `scene3d`/`sp3d`/`extLst`, set `effectRef/@idx="0"`, and strip `outerShdw`/`innerShdw`/`prstShdw` (`pptx_core._strip_effects`). |
| **Slide-layout hero photos** | `slide.slide_layout.shapes` mixes hero photos with thin full-width header/footer strips | Filter layout pictures by BOTH `width.inches > 2.0` AND `height.inches > 1.5`. |
| **DOUGHNUT XML schema order** | Placing `<c:firstSliceAng>` / `<c:holeSize>` after `<c:extLst>` triggers PowerPoint repair prompts | Insert both strictly BEFORE `<c:extLst>` (`pptx_core.configure_doughnut_chart`). |
| **No-logo title push** | Blindly enforcing `title_min_top` on slides without `logo_brand` pushes titles into subtitles | Check `slide_has_logo = any(sh.Name == "logo_brand" ...)` before applying `title_min_top_pt`. |
| **Sample tags & tight-fit** | Naming comparison pills `body_*` or `node_*` makes COM shrink them awkwardly | Name comparison tags `deco_sample_tag_*` (skipped by COM tight-fit and overlap checks). |
| **Protected `deco_*` `spAutoFit` drift** | Default `<a:spAutoFit/>` shifts `Top`/`Height` during COM font passes and fails `--assert-safe-mutation` | Set `tb.text_frame.auto_size = MSO_AUTO_SIZE.NONE` on fixed-geometry `deco_*` textboxes. |

---

## 5. Strict Copy Fidelity, Cross-Slide Hygiene & CJK Checks

- **XML Shape Order Matters (`strict`)**: Forward copy checks concatenate textboxes in XML order. Place `deco_watermark_num` BEFORE main headings or AFTER all body/spec shapes—never between body and spec headings.
- **Do Not Merge Unrelated Source Boxes**: Keep separate source title/subtitle shapes distinct when matching against `source_copy.json`.
- **Cross-Slide Copy-Paste & Visual-Text Audit**: Before refactoring sibling zone/case slides from a template, inspect all sibling slides together to catch stale copy-pasted tags or descriptions contradicted by the actual venue/product photo.
- **Orphan CJK Punctuation**: Inspect rendered PNGs for solitary `，` or `。` wrapping onto a new line; fix with `0.2–0.3pt` font trim or `+0.06–0.08"` width adjustment without editing copy.

---

## 6. XML Hard-Invariant Audit & `500MB+` Forensics

### Clean Pitch Deck XML Invariants (`zipfile` + `slide*.xml`)
1. `shadow_tags == []`: Zero `outerShdw` / `innerShdw` / `prstShdw` tags.
2. `rect_divs == []`: Zero thin rectangle dividers (`w <= 0.04"` or `h <= 0.04"` with span `>= 0.2"`); lines must be `p:cxnSp`.
3. `bad_zh == []`: Under `en-hero-zh-accent` mode, every CJK run satisfies `6.0pt <= sz <= 8.0pt`.
4. `simsun == []`: Zero `SimSun` / `宋体` / `NSimSun` across `<a:latin>`, `<a:ea>`, `<a:cs>`.

### Fast `500MB+` Parsing & EXIF Forensics
- **Zero-Memory Scan**: Never open `500MB+` reference decks via COM just to read copy—open with `zipfile.ZipFile` and parse `ppt/slides/slide*.xml` (`<a:t>` nodes) in milliseconds.
- **Date & Asset Forensics**: When project dates are missing from docs, inspect original photo EXIF timestamps (`PIL.Image.getexif()` tags `36867`/`306`) and cross-verify against public web reports before using `[待补充]`. Screen certificate/letter folders for synthetic mockups or misplaced files before embedding.

### Windows PowerShell 5.1 Discipline
- PowerShell 5.1 lacks `&&`; chain commands with `; if ($LASTEXITCODE -ne 0) { exit 1 }`.
- Write multiline Python logic to `.py` files rather than embedding escaped quotes in `python -c "..."`.
