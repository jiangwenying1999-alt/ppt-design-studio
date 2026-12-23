# Design Principles, Grid System, Icon Engine & Visual References

Load this guide during **Stage 1 (Style & Visual DNA)** and **Stage 2 (Slide Blueprint & Layout)** to ground every slide in formal graphic design principles rather than generic templates.

---

## 1. Gestalt Psychology (格式塔心理学) → Actionable Slide Rules

| Principle | Visual Mechanism | Executable PPT Rule |
| :--- | :--- | :--- |
| **Proximity (接近性)** | Closer elements are perceived as one unit | Enforce **intra-group gap : inter-group gap <= 1 : 2.5** (e.g., heading-to-body `0.06"–0.10"`, item-to-item `0.16"–0.22"`, section-to-section `>= 0.45"`). |
| **Similarity (相似性)** | Shared size, weight, color, or shape signals equal hierarchy | Lock sibling cards/items to identical font tier, color role, icon library, and stroke weight. Never mix random accent hues across parallel items. |
| **Figure-Ground (图底关系)** | Clear foreground vs background separation | Maintain crisp text contrast (`>= 4.5:1` body, `>= 3:1` display). Over real photography, use subtle linear edge gradient scrims (`55%–70% -> 0%`) instead of drop shadows or heavy opaque boxes. |
| **Continuity (连续性)** | Eye follows aligned paths and directional flow | Establish 1–2 dominant vertical/horizontal reading spines per slide. Use directional connectors **only** for real sequence/causality—never between parallel items. |
| **Closure (闭合性)** | Brain completes implied boundaries without boxes | **Whitespace beats borders**: omit decorative card boxes and pale gray slabs on bright editorial slides; let shared margins and negative space define zones. |
| **Common Region (共同区域)** | Enclosed area groups related content | Reserve soft backing mats (`#EFF5FA` / `#F2F6FA`) strictly for isolated 3D renders or dense data-grouped cards that genuinely require containment. |

---

## 2. CRAP Principles, Visual Hierarchy & Reading Flow

- **Contrast (对比)**: Separate hierarchy levels across **at least 2 visual dimensions** simultaneously (size + weight + lightness), e.g., bold dark charcoal primary heading vs smaller muted neutral gray secondary text (`H2 -> H3 -> H4 -> Body` with zero ambiguous in-between steps).
- **Repetition (重复)**: Lock page families, title top anchors, running chrome, accent bar geometry, and series layouts across sibling slides so the deck reads as one authored publication.
- **Alignment (对齐)**: Every element must snap to an explicit grid column or shared baseline. Default to **left-aligned** typography for multi-line copy; restrict center alignment to sparse covers, quotes, or single-focal hero statements.
- **Proximity (亲密性)**: Bind titles tightly to the content they describe and separate unrelated zones with generous negative space.
- **Reading Flow & Whitespace Budget**:
  - **F-Pattern**: Content lists, specs, comparisons, multi-column analytical slides (strong top-left anchor + scannable left-edge lead-ins).
  - **Z-Pattern**: Covers, section dividers, executive thesis slides (top-left logo/kicker -> central hero -> bottom-right payoff/KPI).
  - **Focal Point & Breathing Room**: Limit each slide to **1–2 visual focal points** and preserve **>= 25%–35% open breathing whitespace** (`>= 1` pure uncluttered negative-space zone per slide).

---

## 3. 16:9 Swiss Modular Grid System (`13.333" × 7.50"`)

All structured slides build on `pptx_core.build_swiss_grid()` using a 12-column modular coordinate system:

### Standard Canvas Metrics
- **Canvas**: `13.333" × 7.50"` (widescreen 16:9).
- **Outer Safe Margins**: Left/Right `0.60"–0.75"` (usable width `11.83"–12.13"`), Top `0.45"–0.55"`, Bottom `0.45"–0.55"`.
- **Logo & Title Clearance**: `title_top >= logo_bottom + 0.14"`, always anchored `MSO_ANCHOR.TOP`.
- **Column Gutter**: `0.18"–0.24"` between standard columns; `0.04"–0.06"` hairline white seams for full-bleed photo mosaics.
- **Body Line Measure**: Cap English body columns at `4.2"–4.6"` (~50–70 chars/line) for comfortable reading.

### Recommended Column Splits (12-Column Grid)

| Grid Split | Ratio | Best-Fit Slide Archetypes |
| :--- | :--- | :--- |
| `6 + 6` | `50% / 50%` | Before/After comparison, definition split, balanced dual-pillar analysis |
| `4 + 4 + 4` | `33% × 3` | 3-pillar strategy, 3-column split photo cards, 3-stage process |
| `3 + 3 + 3 + 3` | `25% × 4` | 4-pillar overview, 4-KPI showcase, 4-step workflow |
| `5 + 7` or `4 + 8` | `~35–42% / ~58–65%` | Left editorial narrative + right hero visual/chart/diagram (Golden-ratio asymmetry) |
| `3 + 9` | `25% / 75%` | Left index/kicker rail + right dense matrix, architecture tree, or logo grid |
| **Full-Bleed Split** | `72–75%` photo + `25–28%` white rail | Edge-to-edge architectural/venue case spreads (`x=0, y=0, h=7.50"` bleed) |

---

## 4. Vector Icon Engine & Selection Discipline (`scripts/icons.py`)

`scripts/icons.py` fetches crisp vector SVGs via the **Iconify Batch JSON API**, rasterizes them via `resvg_py`, and caches outputs under `resources/icon_cache/`.

### Multi-Library Selection Matrix
Pass explicit `"prefix:slug"` syntax (or set `library=...`) and call `icons.prefetch_icons([...])` up front in batch (chunks of 40) to prevent HTTP 429 rate limits:

| Prefix | Library | Visual Character | Best Use Cases |
| :--- | :--- | :--- | :--- |
| `ph` *(default)* | **Phosphor Regular** | Balanced geometric modern stroke | Corporate pitch decks, editorial brand decks, general business & architecture |
| `lucide` | **Lucide** | Crisp uniform thin technical stroke | SaaS, software architecture, minimalist tech & product UI flows |
| `tabler` | **Tabler Icons** | High-coverage structured linear stroke | B2B industrial, engineering, logistics, dense operational dashboards |
| `icon-park-outline` | **ByteDance IconPark** | Rich localized domain metaphors | Cultural/tourism, education, Chinese business concepts not in Western sets |

### Icon Usage Red Lines
1. **Single-Library Consistency**: Lock **one icon library and one stroke style** across an entire deck (mix a fallback prefix only when a domain concept truly does not exist in the primary set).
2. **Unboxed Placement**: Strip SaaS/Tailwind thin-bordered circles and square badges around icons. Place bare bold vector icons aligned to 2-line heading height on the left, standalone above headings, or enlarged at heading far-right.
3. **Strict Budget**: Cap at **`<= 6–8` icons per slide** and **`0` icons inside Display KPI number blocks**.
4. **Alias Lookup**: Common legacy names (`shield`, `layers`, `users`, `award`, `rocket`, `clock`, `target`, etc.) auto-map to Phosphor slugs in `icons.LEGACY_PH_ALIASES`; verify exact new slugs on Iconify before batch-fetching.

---

## 5. Visual Reference & Inspiration Directory

When establishing **Visual DNA** for a new deck (Stage 1), use `ego-browser` or `search_web` to inspect layout composition, typography scale, and color proportions from curated design references:

| Category | Reference Sites | High-Signal Search Queries |
| :--- | :--- | :--- |
| **Pitch Decks & Editorial Layouts** | **Pinterest** (`pinterest.com`), **Behance** (`behance.net`), **Dribbble** (`dribbble.com`) | `"editorial pitch deck swiss grid"`, `"minimalist presentation layout typography"`, `"architecture monograph spread layout"`, `"b2b corporate deck clean grid"` |
| **Swiss Grid & Typography** | **Are.na** (`are.na`), **Typographic Posters** (`typographicposters.com`), **Minimal Gallery** (`minimal.gallery`) | `"swiss graphic design grid"`, `"editorial typography hierarchy"`, `"minimalist brand guidelines deck"` |
| **Icon Slug Discovery** | **Iconify** (`icon-sets.iconify.design`), **Phosphor Icons** (`phosphoricons.com`) | Search concept keywords to get exact `ph:<slug>`, `lucide:<slug>`, or `tabler:<slug>` names |
| **Data Visualization & Color** | **FT Visual Vocabulary** (`ft-interactive.github.io/visual-vocabulary`), **Data Viz Project** (`datavizproject.com`), **Coolors** (`coolors.co`) | Match chart form to data relationship (deviation, correlation, ranking, part-to-whole, change over time) |

> **Source-Truth Boundary**: External reference websites are strictly for **Visual DNA inspiration** (grid proportion, whitespace rhythm, typography contrast, color ratio). Never copy copyrighted imagery or inject external benchmark facts/metrics into client decks.
