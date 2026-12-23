---
name: ppt-design-studio
description: Design, build, refactor, and QA-audit professional PowerPoint (.pptx) decks with Gestalt/CRAP design principles, 12-column Swiss modular grid, extensible Style Tokens (Swiss grid, Dark Tech, Editorial Warm, Consulting Mono, Institutional Navy, or extracted from reference screenshots/PDF/PPTX), Iconify multi-library vector icons, strict bilingual EN+ZH & 5-level heading typography locks (H1–H5 + note), native editable vector infographics, real data-driven OOXML charts, and automated COM tight-fit + 8-rule audit. Trigger on requests to create/design/beautify/refactor a PPT or PPTX deck, extract/match a visual slide style, fix bilingual fonts or layout collisions, or convert text content into clean editable slide infographics.
---

# PPT Design Studio (`ppt-design-studio`)

Deterministic 6-stage PowerPoint engineering pipeline supporting **Mode A (Create from scratch)**, **Mode B / B+ (Refactor / in-place co-edit)**, and **Mode B++ (500MB+ zero-loss icon patch)**, with adaptive 4 language modes (`zh`, `en`, `en-zh`, `zh-en`), pluggable Style Tokens, and strict copy-fidelity + native editability guarantees.

### Reference Routing (Read On Demand)
- **Design principles, Gestalt/CRAP, 12-col Swiss grid, Iconify icon libraries & Pinterest/Behance inspiration**: [`references/design_principles_and_references.md`](references/design_principles_and_references.md)
- **Layout catalog, `H1–H5 + note` typography table, character budgets & editability boundary**: [`references/layout_and_infographic_catalog.md`](references/layout_and_infographic_catalog.md)
- **Custom style extraction (`.pptx` / PDF / screenshot → Style Token JSON)**: [`references/style_extraction_guide.md`](references/style_extraction_guide.md)
- **Mode B+/B++ co-editing, OOXML traps, zero-shadow XML strip & 500MB+ forensics**: [`references/engineering_gotchas_and_inplace_editing.md`](references/engineering_gotchas_and_inplace_editing.md)

---

## Eight Battle-Tested Iron Laws (Non-Negotiable)

1. **Dual-Script OOXML Font Lock**: Never rely on `run.font.name` alone (causes silent CJK fallback to `SimSun`/`宋体`). Always lock `<a:latin>`, `<a:ea>`, and `<a:cs>` via `pptx_core.enforce_dual_fonts_all_slides()`, reinforced by PowerPoint COM (`NameAscii`/`NameOther`/`NameFarEast`).
2. **Global `H1–H5 + note` Typography Lock & Zero-Drift `H2`**: Always pull heading sizes from `style["typography"]["headings"]` via `get_heading_spec()` / `add_heading_box()` (canonical table in `references/layout_and_infographic_catalog.md`). Keep `H2` (`title_main`) at strict **±0pt zero drift** across content slides (`>0.2pt` = QA FAIL); widen the box or tighten phrasing rather than shrinking `H2`. Under `en-hero-zh-accent` pitch deck mode, hard-cap all Chinese text runs at `6.0–8.0pt`.
3. **Top Anchor, Bilingual Symmetry, Line Measure & Good Rag**:
   - Set `MSO_ANCHOR.TOP` on main titles with `title_top >= logo_bottom + 0.14"`. In `en-zh` / `zh-en` modes, merge primary + secondary copy into **one textbox** (`line_spacing = 1.0`, `space_before = 2–6pt`), stack bilingual subheadings vertically on 2 lines (never `EN 中文` on one line), separate tiers by both size and lightness, cap EN body width at `4.2"–4.6"`, and maintain 100% bilingual coverage.
   - **Good Rag Line-Breaking & Edge Control**: For ragged-right body copy and multi-line titles, eliminate **widows/runts** (never leave 1 English word or 1–2 Chinese characters alone on the last line; keep last line `>= 25%` of measure) and **staircase/wedge rags** (avoid 3+ monotonically stepping lines). Keep **phrase bonds** intact: never strand EN articles/determiners (`a/an/the/this/every/each/no`), titles (`Mr./Dr./Fig.`), lone letters/`&`, or number+unit pairs (`37,000 m²`, `18 Years`) at line end, nor start a line with a dash (`–`/`—`/`-`); in ZH, enforce kinsoku (no closing punctuation at line start, no opening punctuation/currency at line end), keep numbers with units, and avoid stranding `不/没/很/最/更/每/第/这/那` at line end or `的/了/地/得/着/吗/呢/吧/们` at line start. When tightening/loosening via character spacing (`spc`) to fix rags/widows, stay within `±20` (1/1000 em) and keep EN auto-hyphenation off.
4. **Strict Copy Fidelity & Asset Truth (Default `copy_policy = strict`)**: Never fabricate names, dates, metrics, headers, or selling points not verified in client `FACT_SOURCES`. Isolate industry `BENCHMARK_REFS` (structure/narrative only—zero factual leakage). If a case has **photos only**, render a pure full-bleed photo wall + minimal title (zero invented captions); if assets are pending, render neutral placeholders only. Never substitute AI images for `EVIDENCE / PRODUCT_PROOF` (real venues, products, data, official logos); AI imagery is restricted to non-factual `ATMOSPHERE / METAPHOR`.
5. **Anti-"AI Slop", Zero-Shadow Flat & Pure Vector Lines**:
   - Ban capsule/pill spam, heavy matte gray slabs (`#EBEBEB`), mismatched multi-blue gradients, SaaS boxed/circled icon badges, CAD crosshairs (`+`), fake leader lines, concentric rings, orbital ellipses, vertical dot-timelines for static lists, unrequested report eyebrows, and internal meta-notes in client copy.
   - Strip all hidden PowerPoint theme drop shadows (`strip_shadow` / `effectRef idx="0"`); use subtle edge gradient scrims over photography for legibility.
   - Draw every divider/rule/branch with native `MSO_CONNECTOR.STRAIGHT` (`p:cxnSp`)—never thin rectangles (`w <= 0.04"` or `h <= 0.04"`). Every line must have a semantic owner (`LABEL_MARKER`, `REGION_SEPARATOR`, `SEQUENCE`, `BOUNDARY`); draw `connector_*` *before* `node_*`.
   - Cap icons at `<= 6–8` per slide (`0` in KPI blocks); preserve `>= 1` pure breathing whitespace zone (`>= 25%–35%` whitespace).
6. **Media Priority, Image Integrity & Canvas Hygiene**: Follow `Real Photography > Atmospheric Backdrop > Vector Line Art > Geometric Infographic`. Never mix real architectural photos with line art on one slide, never drop original real photos when redesigning, and never stretch photos (crop via `crop_image_to_ratio`). Clip protruding ambient RGBA layers inside canvas via `clip_ambient_pictures_to_canvas()`. Never mutate `p.runs` without snapshotting `list(p.runs)`.
7. **COM Safe Tight-Fit & Non-Destructive Versioning**: Use `com_fit_and_render.py` to shrink loose boxes safely without breaking line wraps or alignment. Never overwrite source or open `.pptx` files—always output via `next_version_path()`.
8. **Conflict Precedence & Repair Order**:
   - **Precedence**: `Facts & Copy Fidelity > Accessibility & Native Editability > Page Role/Semantics > Style Token Grammar > Decoration`.
   - **Repair**: Fix overflow/overlap/crop/contrast first → simplify copy/re-layout → reduce font size only as last resort (never drift `H2`). Cap automated repair loops at 2 rounds.

---

## Six-Stage Deterministic Workflow

### Stage 0: Triage, Source Ingestion & Copy Policy
- Identify mode: **Mode A** (new deck), **Mode B** (full refactor), **Mode B+** (in-place co-edit of specific slides—read `engineering_gotchas_and_inplace_editing.md` first), **Mode B++** (`500MB+` zero-loss icon patch via `scripts/patch_icons_inplace.py`), or **Standalone Replacement Pack** (compact `.pptx` + slide mapping when master deck is huge or user-locked).
- **Multi-Format `FACT_SOURCES` Ingestion**: When the user supplies heterogeneous source files (`.pdf`, `.docx`, `.xlsx`, `.pptx`, `.md`, `.txt`, `.csv`, `.json`, `.html`), run `scripts/extract_sources.py` first to generate a verified `fact_sources.json` (+ Markdown digest) with deduplicated numeric/date anchors before drafting slides:
  ```powershell
  python "C:\Users\admin\.agents\skills\ppt-design-studio\scripts\extract_sources.py" --inputs "<file_or_dir>" --out-json "<fact_sources.json>" --out-md "<fact_sources.md>"
  ```
- Lock `lang_mode` (`zh` | `en` | `en-zh` | `zh-en`) and `copy_policy = strict`. For Mode B, extract baseline copy manifest first (`pptx_core.extract_deck_copy_manifest` or `extract_sources.py`).
- **3-Slide Sample-First Gate**: For Mode A decks of `8+` slides, build **3 heterogeneous representative native slides** (e.g., Strategy/Analytical, Relationship/Diagram, Immersive/Hero) + 1 montage sheet to lock Visual DNA before batch-generating the full deck.

### Stage 1: Style Token & Visual DNA Resolution
- Select a built-in preset from `resources/styles/`: `swiss-light-blue`, `dark-tech-cyan`, `editorial-warm-sand`, `minimal-consulting-mono`, or `institutional-navy`.
- If the user provides a reference `.pptx`, screenshot, or PDF, follow `references/style_extraction_guide.md` and validate:
  ```powershell
  python "C:\Users\admin\.agents\skills\ppt-design-studio\scripts\style_loader.py" validate "<style.json>"
  ```
- For fresh creative direction, consult `references/design_principles_and_references.md` (Pinterest/Behance/Are.na inspiration & Visual DNA axes).

### Stage 2: Design-First Blueprint & Relationship Routing
Read `references/design_principles_and_references.md` and `references/layout_and_infographic_catalog.md`:
- Apply **Gestalt** (proximity ratio <= 1:2.5, closure via whitespace, figure-ground scrims) and **CRAP** on `build_swiss_grid()` (12-column Swiss grid).
- Declare **Page Families & Rhythm Budget** for `8+` slide decks (mix sparse vs evidence-rich densities, cap consecutive dark slides, match audience emotional temperature).
- Enforce **Same-Series Visual Consistency** across catalog/equipment series (one unified skeleton + color anchor; default `render_narrow_side_showcase`).
- Route **Relationship-First**: keep prose/definitions/quotes in editorial text layouts; only invoke vector infographics or native `<c:chart>` rings when content genuinely matches that structure. Escalate overflows under `strict` without silent truncation.

### Stage 3: Deterministic Build (`scripts/`)
- Assemble slides with `scripts/pptx_core.py`, `scripts/infographics.py`, and `scripts/icons.py` (Iconify batch engine: default `ph`, also `lucide`, `tabler`, `icon-park-outline`; always call `prefetch_icons()` to avoid HTTP 429).
- Assign canonical semantic names (`title_main`, `title_h1*..title_h5*`, `note_*`, `body_*`, `node_*`, `card_bg_*`, `deco_*`, `photo_*`, `logo_brand`, `chart_*`, `footer_bar`) so Stage-4 tight-fit and Stage-5 QA bind accurately.
- Finish with `enforce_dual_fonts_all_slides(prs, style)` and `clip_ambient_pictures_to_canvas(prs)`.

### Stage 4: COM Tight-Fit & Visual Render
Run `com_fit_and_render.py` (in **Mode B+**, pass `--fit-slides "<changed_indices>" --assert-safe-mutation`; pass `--snug-nodes` to snug-fit `node_*` widths):
```powershell
python "C:\Users\admin\.agents\skills\ppt-design-studio\scripts\com_fit_and_render.py" --input "<stage1.pptx>" --output "<final_vN.pptx>" --style "<style_id_or_json>" --render-dir "<png_dir>" --montage --verify-editable --assert-safe-mutation
```

### Stage 5: Dual-Layer QA & Subtractive Sign-Off
1. Run the 8-rule automated auditor (`0 violations` required for `PASS`):
   ```powershell
   python "C:\Users\admin\.agents\skills\ppt-design-studio\scripts\qa_audit.py" --pptx "<final_vN.pptx>" --style "<style_id_or_json>" --lang-mode "<zh|en|en-zh|zh-en>" --source-copy "<manifest.json>" --copy-policy strict --out-json "<audit.json>"
   ```
2. Visually inspect the montage contact sheet and targeted modified PNGs (`read_file`) to catch clipping, orphan CJK punctuation (`，` / `。`), or framing issues.
3. **Subtractive Art-Direction Gate** before delivery:
   - [ ] Noise stripped (no fake eyebrows, CAD crosshairs, leader lines, duplicate flow strips, internal meta-notes)
   - [ ] Box-model stripped (no pill spam, no boxed icon badges, no thin-rectangle lines, zero hidden drop shadows)
   - [ ] Gestalt/CRAP verified (strict grid alignment, clear contrast, `<= 6–8` icons/slide, `>= 1` breathing whitespace zone)
   - [ ] Bilingual 2-line vertical subheadings + `H2` zero-drift + clean punctuation/unit spacing + Good Rag check (no 1-word/1–2-char widows, last line `>= 25%`, no staircase rags, phrase bonds intact, tracking `<= ±20`)
   - [ ] Real photography & native editability preserved (`node_*` / `<c:chart>` verified)
