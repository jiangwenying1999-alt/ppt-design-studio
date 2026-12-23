# Style Extraction & Extension Guide

Use this SOP whenever the user supplies a visual style reference (an existing `.pptx`, a PNG/JPG screenshot, or a PDF deck) instead of selecting one of the 5 built-in presets (`swiss-light-blue`, `dark-tech-cyan`, `editorial-warm-sand`, `minimal-consulting-mono`, `institutional-navy`).

## Path A: Reference is a `.pptx` File (Automated Extraction)

1. Run the extractor CLI:
   ```powershell
   python "C:\Users\admin\.agents\skills\ppt-design-studio\scripts\style_loader.py" extract "<ref.pptx>" --out "<target.json>" --id "<custom-id>" --name "<Display Name>"
   ```
2. Inspect the generated JSON and refine edge details if needed:
   - Verify `palette.bg_canvas`, `brand_primary`, `brand_secondary`, `text_primary`, `text_secondary`.
   - Verify `typography.latin_font` and `typography.cjk_font` (never leave `SimSun` / `宋体` as CJK font; default to `HarmonyOS Sans SC` or `Microsoft YaHei` if unstyled).
   - Inspect and lock `typography.headings` (`h1..h5`, `note`) from the reference deck once before slide generation so `H2` (`title_main`) and secondary headings never drift across slides.
   - Verify `grid.logo_box` and `title_top` preserve at least `0.14"` vertical clearance below the Logo.
3. Validate with:
   ```powershell
   python "C:\Users\admin\.agents\skills\ppt-design-studio\scripts\style_loader.py" validate "<target.json>"
   ```

## Path B: Reference is a Screenshot (PNG/JPG) or PDF

1. Render key representative pages if PDF (e.g., Cover, Overview/TOC, Content Card, Dark/Highlight Slide) via `pymupdf` and inspect visually with `read_file`.
2. Sample visual tokens systematically:
   - **Canvas & Surfaces**: Pick `bg_canvas` (slide backdrop), `bg_surface` (card/panel fill), `bg_surface_alt` (secondary block), `divider` (1pt hairline/rule).
   - **Brand & Contrast**: Pick `brand_primary` (dominant accent bars, badges, headings), `brand_secondary` (darker/deeper support hue), `text_primary` (headings/body), `text_secondary` (captions/subtitles), `text_on_brand` (`#FFFFFF` on bright accents, `#0B1120` on neon/bright dark-mode accents).
   - **Typography & Bilingual Scale**: Match Latin font (`Inter`, `Helvetica Neue`, `Segoe UI`) and CJK font (`HarmonyOS Sans SC`, `PingFang SC`, `Noto Sans SC`). Keep `line_spacing: 1.0`, ensure EN pt > ZH pt when bilingual, and lock the 6-tier `typography.headings` ladder (`h1..h5`, `note`) up front so every slide reuses identical heading sizes.
   - **Geometry & Chrome**: Measure corner rounding (`0.0` for sharp Swiss, `0.03–0.05` for soft editorial cards), margin left/right (`0.60"–0.75"`), whether page numbers / decorative stars are shown, and `clip_ambient_layers_to_canvas: true`.
3. Write the JSON conforming to the Style Token Schema (`resources/styles/swiss-light-blue.json` is the canonical schema template) and validate it with `style_loader.py validate <json>`.

## Continuous Visual DNA Axes & Page-Family Notes

Alongside hex colors and `pt` sizes, capture the deck's continuous Visual DNA profile in your project notes (keeping the Style Token JSON schema unchanged for `style_loader.py validate`):
- **7 Continuous Axes**: `energy` (restrained ↔ expressive), `rigor` (exploratory ↔ systematic), `warmth` (cool ↔ warm), `contrast` (quiet ↔ dramatic), `density` (sparse ↔ evidence-rich), `materiality` (flat ↔ tactile/luminous), and `image_agency` (supporting ↔ dominant).
- **Page Families & Rhythm Budget**: Record the distinct page families (e.g., Cover/Pivot, Analytical, Comparison, Immersive), which slides may use dark/image-led pivots, and explicit anti-rules (e.g., no separate dashboard palette on comparison slides, no decorative pill spam).

## Optional Permanent Registration

- Only save a newly extracted Style Token permanently into `C:\Users\admin\.agents\skills\ppt-design-studio\resources\styles\<style-id>.json` when the user asks to reuse/save this style across future decks; otherwise keep project-specific style JSONs in the project folder or `scratch/`.
