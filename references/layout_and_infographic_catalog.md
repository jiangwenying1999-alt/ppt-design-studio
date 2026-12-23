# Layout, Typography & Infographic Catalog (Relationship-First Routing)

Canonical reference for the `H1–H5 + note` typography ladder, layout primitives, relationship-first infographic routing, strict copy escalation, and native editability boundaries.

---

## 1. Canonical 6-Tier Typography Ladder (`H1–H5 + note`)

Never hand-code raw heading sizes across slides. Resolve sizes from `style["typography"]["headings"]` via `pptx_core.get_heading_spec(style, level, lang_mode)` or render via `pptx_core.add_heading_box()`:

| Tier | Semantic Name | Role | Bilingual (`en / zh`) | Pure ZH (`zh_only`) | Bold | QA Rule #8 Policy |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| `h1` | `title_h1*` | Cover / Section Divider Title | `38.0 / 20.0pt` | `34.0pt` | `True` | Soft warning (`>0.2pt`) |
| `h2` | `title_main`, `title_h2*` | Content Slide Main Title | `26.0 / 10.0pt` | `24.0pt` | `True` | **Hard lock (`>0.2pt` -> FAIL)** |
| `h3` | `title_h3*` | Core Module / Zone Heading | `19.0 / 10.5pt` | `18.0pt` | `True` | Soft warning (`>0.2pt`) |
| `h4` | `title_h4*` | Card Title / Lead Heading | `14.5 / 8.5pt` | `14.0pt` | `True` | Soft warning (`>0.2pt`) |
| `h5` | `title_h5*` | List Item / Bullet Heading / Kicker | `9.5 / 7.5pt` | `10.5pt` | `True` | Soft warning (`>0.2pt`) |
| `note` | `note_*`, `footer_bar` | Annotation / Source / Footer | `7.0 / 6.5pt` | `7.5pt` (footer `6.5pt`) | `False` | Soft warning (`>0.2pt`) |

- **International Pitch Deck Preset (`en-hero-zh-accent`)**: For dramatic EN-large / ZH-subtle hierarchy, keep EN bold (`H1 40–44pt`, `H2 28pt`, `H3 19pt`, `H4 14.5pt`, `Body EN 9.5pt`, `Display KPI 38–48pt`) and **hard-cap all Chinese runs at `6.0–8.0pt`** (`>8.0pt` = OOXML audit FAIL).
- **`H2` Zero-Shrinkage**: If a main title runs wide, expand `w_in` (up to `usable_w`) or tighten wording—never silently shrink below the locked `H2` size.

---

## 2. Photo-Backed & Series Layout Primitives (`pptx_core.py` / `infographics.py`)

- **Same-Series Visual Consistency (Catalogs / Equipment / Zones)**: All slides in a series MUST share **ONE unified skeleton**, unified `brand_primary`, top chrome (`add_top_running_header`), and typography hierarchy:
  - **Default Series Showcase → `render_narrow_side_showcase`**: `~33%` (`4.35"`) left brand column with white text + right `add_photo_contrast_mat` (`#EFF5FA`, `~7.9"` wide) so portrait, square, and wide isolated renders contain-fit cleanly without clipping.
  - **Panoramic Series Showcase → `render_bottom_bar_showcase`**: Top `~66%` panoramic photo stage + `2.54"` bottom brand band—use only when every item in the series is panoramic or explicitly requested.
- **Backing Mat Discipline**: Reserve `add_photo_contrast_mat` (`#EFF5FA`) strictly for isolated 3D/white-background product renders. On bright corporate pitch decks, place photos, scans, certificates, and logos directly on the clean white canvas.
- **2-Tier Verbatim Spec Hierarchy (`add_two_tier_spec_textbox`)**: Break dense specs cleanly at natural clause punctuation (`，` / `；` / `、`) into **Line 1 Bold Lead-in (`9.6–10.0pt`)** + **Line 2 Regular Detail (`8.2–8.9pt`)** without altering any words.
- **Signature Media Primitives**:
  - `add_photo_grid`: Uniform aspect-cropped photo tiles (`PIL.ImageOps.fit`, never stretched) + single-box captions.
  - `render_split_photo_cards`: 3-column flush top photos overlapping solid rounded `brand_primary` bottom cards with white vector icon + bilingual copy.
  - `render_photo_module_cards` / `render_icon_feature_list` / `render_split_hero_dashboard`: Structured photo/icon/dashboard modules.
  - `make_photo_placeholder_png`: High-DPI dot-grid PNG with clear replaceable tag for pending imagery.
  - `prepare_aligned_circular_portrait`: IPD & horizontal eye-line normalized circular headshots (`4x` anti-aliased) so multi-person rows share uniform scale.
  - `add_minimal_safety_footnote`: Slim `0.035"` vertical amber accent bar + icon + `7.7–8.2pt` footnote (replaces chunky warning boxes).
  - `add_ambient_glow`: Canvas-clipped luminous accents when enabled in `chrome.ambient_glow`.

---

## 3. Relationship-First Infographic Routing (`infographics.py`)

**Never force plain prose into a diagram if the logical relationship does not exist.** Never put arrows between parallel items (`pillar_cards`).

| Content Relationship | Engine / Primitive | Do NOT Use When... |
| :--- | :--- | :--- |
| Quote, manifesto, speech excerpt | `render_quote_callout` | Content is a dense table or step list |
| Concept definition, policy clause, terms | `render_definition_split` | Short multi-point metrics |
| Ordinary narrative prose (>150 chars) | `render_structured_narrative` | Items are strictly numerical KPIs |
| Quantitative numbers / highlights (3–6) | `render_kpi_grid` | Fewer than 2 distinct numbers |
| Parallel pillars / modules / values (2–4) | `render_pillar_cards` (`top_bar` / `split_header`) | Each pillar exceeds 95 chars |
| Ordered sequential steps / SOP (3–5) | `render_process_flow` | Items are independent/unordered |
| Closed-loop causal flywheel (3–5) | `render_flywheel_loop` | Relationship is linear one-way |
| Chronological milestones / roadmap (3–6) | `render_timeline` | No dates/time sequence exists |
| 2x2 strategic comparison / priority matrix | `render_quadrant_matrix` | Only 2 or 3 non-matrix points |
| 4 pillars with central thematic anchor | `render_center_hub_cards` | >4 pillars or non-thematic prose |
| Funnel conversion / hierarchical pyramid (3–5) | `render_funnel_pyramid` | No progressive narrowing/tiering |
| Percentage shares / scores / progress (2–4) | `render_donut_metrics` (**true `<c:chart>`**) | Non-numeric qualitative text |
| Centered category overview around KPI ring | `render_center_donut_cards` (**true `<c:chart>`**) | >4 categories or zero numeric breakdown |

---

## 4. Character Budgets & Strict Copy Escalation

Default `copy_policy = strict` (zero unauthorized additions, deletions, or rewrites):
1. Check `infographics.LAYOUT_BUDGETS` (e.g., `pillar_cards <= 95` chars/card; `process_flow <= 75` chars/step; `definition_split <= 360` chars; `structured_narrative <= 650` chars).
2. **Exceeds Graphic Card Budget**: Switch automatically to a spacious editorial layout (`definition_split` / `structured_narrative`) keeping 100% verbatim copy.
3. **Exceeds Single-Slide Editorial Budget**: Use existing authorization for `split_ok` or `rewrite_ok`. With flexible page count and no split restriction, preserve all copy across readable slides. If constraints still conflict, ask only which constraint may change and continue unaffected slides. Never silently truncate qualifiers, conditions, or disclaimers.

---

## 5. Corporate Pitch Deck Verified Archetypes

1. **Open-White Proof & Logo Grid**: Place unboxed certificate/patent/letter scans directly on white. Normalize partner logos inside a clean `#E2E8F0` hairline grid (`MSO_CONNECTOR.STRAIGHT`), banning background circles or diagonal X-lines.
2. **Pure Full-Bleed Case Spread**: For photo-only case folders, render edge-to-edge multi-photo mosaics (`0.04"–0.06"` hairline white seams, clustered by dominant HSV hue) + minimal title over a subtle edge gradient scrim—zero invented captions. For pending cases, render client logo + neutral dashed wireframe slots only.
3. **Executive / Founder Portrait Hero**: Solid brand-primary canvas (no gradient) + uncropped full-height transparent PNG portrait flush to bottom edge + clean left-aligned verbatim title stack on the opposite side.
4. **Faithful Architecture Diagrams & Display KPIs**: Express real organizational, platform, or delivery hierarchies with native editable connectors (`org tree`, `2-tier bus`, or `orthogonal closed-loop`) instead of generic card boxes. Style Display KPIs with bold primary digits + `~60%`-size bold units (`m²`, `+`, `%`, `Years`).

---

## 6. Native Editability & PNG vs SVG Fallback Boundary

- **Structural Infographics (`render_*`)**: Every text element lives in a discrete selectable `node_*` / `body_*` `TextFrame` over separate AutoShape/Connector containers—never baked into slide-sized bitmaps.
- **Data-Driven Charts (`render_donut_metrics`, `render_center_donut_cards`)**: Built via `add_chart(XL_CHART_TYPE.DOUGHNUT, ...)` with an embedded `.xlsx` workbook (`Edit Data / 编辑数据` redraws live).
- **Fallback Boundary**:
  - **PNG (Bitmap)**: Raster pixels only; scalable/croppable as image, not element-editable.
  - **SVG (Vector)**: Scales losslessly as one composite object; only desktop PowerPoint 2019 / Microsoft 365 supports right-click **"Convert to Shape / 转换为形状"** (older PPT / some WPS builds do not). Use SVG/PNG only for organic illustrations or geographic maps, and state the editability boundary clearly.
