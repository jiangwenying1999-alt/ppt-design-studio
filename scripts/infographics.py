#!/usr/bin/env python3
"""
Slide layout & infographic engines:
- 3 Editorial Text Layouts (quote_callout, definition_split, structured_narrative)
- 7 Native Vector Structural Infographics (kpi_grid, pillar_cards, process_flow,
  flywheel_loop, timeline, quadrant_matrix, funnel_pyramid)
- Native Data-Driven OOXML Charts (donut_metrics, center_donut_cards)
- Center Hub & Unified Showcase Engines (center_hub_cards, narrow_side_showcase, bottom_bar_showcase)
"""

from __future__ import annotations

import math

from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from icons import add_icon, add_icon_badge
from pptx_core import (
    add_ambient_glow,
    add_contained_picture,
    add_fitted_picture,
    add_minimal_safety_footnote,
    add_photo_contrast_mat,
    add_rect,
    add_styled_textbox,
    add_two_tier_spec_textbox,
    configure_doughnut_chart,
    hex_to_rgb,
    set_slide_background,
)

# Approximate max character budgets per item before triggering layout switching.
LAYOUT_BUDGETS = {
    "kpi_grid": {"max_items": 6, "max_label_chars": 28, "max_desc_chars": 55},
    "pillar_cards": {"max_items": 4, "max_title_chars": 24, "max_body_chars": 95},
    "process_flow": {"max_items": 5, "max_title_chars": 20, "max_body_chars": 75},
    "flywheel_loop": {"max_items": 5, "max_title_chars": 18, "max_body_chars": 60},
    "timeline": {"max_items": 6, "max_title_chars": 22, "max_body_chars": 65},
    "quadrant_matrix": {"max_items": 4, "max_title_chars": 22, "max_body_chars": 110},
    "funnel_pyramid": {"max_items": 5, "max_title_chars": 24, "max_body_chars": 75},
    "donut_metrics": {"max_items": 4, "max_label_chars": 24, "max_desc_chars": 65},
    "center_donut_cards": {"max_items": 4, "max_title_chars": 24, "max_body_chars": 140},
    "center_hub_cards": {"max_items": 4, "max_title_chars": 24, "max_body_chars": 130},
    "definition_split": {"max_body_chars": 360},
    "structured_narrative": {"max_body_chars": 650},
}

RELATION_TO_PRIMITIVE = {
    "quote": "quote_callout",
    "definition": "definition_split",
    "clause": "definition_split",
    "narrative": "structured_narrative",
    "metrics": "kpi_grid",
    "parallel": "pillar_cards",
    "sequence": "process_flow",
    "cycle": "flywheel_loop",
    "chronology": "timeline",
    "matrix_2x2": "quadrant_matrix",
    "hierarchy": "funnel_pyramid",
    "share": "donut_metrics",
}


def recommend_layout(
    relation: str,
    items: list[dict] | None = None,
    total_chars: int = 0,
    copy_policy: str = "strict",
) -> dict:
    """
    Relationship-First Routing with budget-triggered layout fallback.
    Never suggests silent text deletion under copy_policy == 'strict'.
    """
    primitive = RELATION_TO_PRIMITIVE.get(relation, "structured_narrative")
    items = items or []
    budget = LAYOUT_BUDGETS.get(primitive, {})

    if not items:
        if total_chars > 340 and primitive == "definition_split":
            return {
                "layout": "structured_narrative",
                "reason": "Long verbatim prose exceeds definition_split budget; routed cleanly without modifying text.",
                "action": "switch_layout",
            }
        return {"layout": primitive, "reason": "Matched content relationship directly.", "action": "render"}

    max_items = budget.get("max_items", 99)
    max_body = budget.get("max_body_chars", 999)
    max_item_len = max(
        (len((it.get("body") or it.get("desc") or "")) for it in items),
        default=0,
    )

    if len(items) > max_items or max_item_len > max_body:
        if primitive in ("pillar_cards", "process_flow", "quadrant_matrix", "timeline"):
            if total_chars <= LAYOUT_BUDGETS["structured_narrative"]["max_body_chars"]:
                return {
                    "layout": "structured_narrative",
                    "reason": (
                        f"Text length ({max_item_len} chars) or item count ({len(items)}) exceeds {primitive} card budget; "
                        "switching to spacious structured_narrative to keep 100% verbatim copy."
                    ),
                    "action": "switch_layout",
                }
        return {
            "layout": "structured_narrative",
            "reason": (
                "Single-slide budget exceeded even for spacious layout; ask user before splitting slides or editing copy."
                if copy_policy == "strict"
                else "Budget exceeded; split slide per authorized copy_policy."
            ),
            "action": "ask_user_to_split" if copy_policy == "strict" else "split_slide",
        }

    return {"layout": primitive, "reason": "Matched content relationship within budget.", "action": "render"}


def _card_radius(style: dict) -> float:
    return style["chrome"].get("card_radius_adj", 0.04)


# ---------------------------------------------------------------------------
# 1. Three Editorial Text Layouts
# ---------------------------------------------------------------------------

def render_quote_callout(
    slide,
    box: dict,
    style: dict,
    quote_primary: str,
    quote_secondary: str | None = None,
    attribution: str | None = None,
    lang_mode: str = "zh",
) -> None:
    """Render a clean editorial quote/manifesto layout with accent left bar."""
    pal = style["palette"]
    pad_x = 0.42
    qy = box["top"] + box["height"] * 0.16
    qh = max(box["height"] * 0.68, 2.2)

    add_rect(slide, box["left"], qy, 0.08, qh, pal["brand_primary"], name="deco_quote_bar")
    add_rect(
        slide,
        box["left"] + 0.08,
        qy,
        box["width"] - 0.08,
        qh,
        pal["bg_surface"],
        name="card_bg_quote",
    )

    blocks = [
        {
            "primary": quote_primary,
            "secondary": quote_secondary,
            "role": "cover_title" if len(quote_primary) < 60 else "card_title",
            "bold": True,
        }
    ]
    if attribution:
        blocks.append(
            {
                "primary": attribution,
                "role": "body",
                "color": pal["brand_primary"],
                "bold": True,
                "space_before": 14.0,
            }
        )

    add_styled_textbox(
        slide,
        box["left"] + pad_x,
        qy + 0.36,
        box["width"] - pad_x * 1.8,
        qh - 0.72,
        blocks,
        style,
        lang_mode=lang_mode,
        v_anchor=MSO_ANCHOR.MIDDLE,
        name="body_quote_text",
    )


def render_definition_split(
    slide,
    box: dict,
    style: dict,
    term_primary: str,
    term_secondary: str | None = None,
    body_primary: str = "",
    body_secondary: str | None = None,
    notes: list[str] | None = None,
    lang_mode: str = "zh",
) -> None:
    """Two-column editorial split for definitions, clauses, and rich verbatim prose."""
    pal = style["palette"]
    gutter = 0.36
    left_w = box["width"] * 0.34
    right_x = box["left"] + left_w + gutter
    right_w = box["width"] - left_w - gutter

    add_rect(
        slide,
        box["left"],
        box["top"],
        left_w,
        box["height"],
        pal["bg_surface"],
        line_hex=pal["divider"],
        line_pt=0.75,
        radius_adj=_card_radius(style),
        name="card_bg_def_left",
    )
    add_rect(slide, box["left"], box["top"], left_w, 0.08, pal["brand_primary"], name="deco_def_accent")

    add_styled_textbox(
        slide,
        box["left"] + 0.30,
        box["top"] + 0.34,
        left_w - 0.60,
        box["height"] - 0.68,
        [
            {
                "primary": term_primary,
                "secondary": term_secondary,
                "role": "card_title",
                "size": 20,
                "bold": True,
            }
        ],
        style,
        lang_mode=lang_mode,
        name="node_def_term",
    )

    body_blocks = [
        {
            "primary": body_primary,
            "secondary": body_secondary,
            "role": "body",
            "size": 12.5 if lang_mode == "zh" else style["typography"]["scale"]["body"]["en"],
        }
    ]
    if notes:
        for note in notes:
            body_blocks.append(
                {
                    "primary": note,
                    "role": "body",
                    "color": pal["text_secondary"],
                    "bold": False,
                    "space_before": 8.0,
                }
            )

    add_styled_textbox(
        slide,
        right_x,
        box["top"] + 0.14,
        right_w,
        box["height"] - 0.28,
        body_blocks,
        style,
        lang_mode=lang_mode,
        name="body_def_prose",
    )


def render_structured_narrative(
    slide,
    box: dict,
    style: dict,
    sections: list[dict],
    cols: int = 2,
    lang_mode: str = "zh",
) -> None:
    """
    Spacious Swiss-grid narrative layout for multi-paragraph prose and long verbatim explanations.
    Each section: { "heading": str, "heading_secondary": str|None, "body": str, "body_secondary": str|None }
    """
    pal = style["palette"]
    gutter = style["grid"]["gutter"] * 1.5
    n = max(1, len(sections))
    cols = min(max(1, cols), n)
    rows = (n + cols - 1) // cols

    col_w = (box["width"] - gutter * (cols - 1)) / cols
    row_gap = 0.28
    row_h = (box["height"] - row_gap * (rows - 1)) / rows

    for idx, sec in enumerate(sections):
        r = idx // cols
        c = idx % cols
        x = box["left"] + c * (col_w + gutter)
        y = box["top"] + r * (row_h + row_gap)

        add_rect(slide, x, y, 0.36, 0.045, pal["brand_primary"], name=f"deco_narr_bar_{idx+1}")
        blocks = []
        if sec.get("heading"):
            blocks.append(
                {
                    "primary": sec["heading"],
                    "secondary": sec.get("heading_secondary"),
                    "role": "card_title",
                    "bold": True,
                }
            )
        if sec.get("body"):
            blocks.append(
                {
                    "primary": sec["body"],
                    "secondary": sec.get("body_secondary"),
                    "role": "body",
                    "size": 11.0 if lang_mode == "zh" else style["typography"]["scale"]["body"]["en"],
                    "space_before": 7.0 if sec.get("heading") else 0.0,
                }
            )
        add_styled_textbox(
            slide,
            x,
            y + 0.14,
            col_w,
            row_h - 0.16,
            blocks,
            style,
            lang_mode=lang_mode,
            name=f"body_narrative_{idx+1}",
        )


# ---------------------------------------------------------------------------
# 2. Seven Native Vector Structural Infographics (AutoShapes + Connectors)
# ---------------------------------------------------------------------------

def render_kpi_grid(
    slide,
    box: dict,
    style: dict,
    metrics: list[dict],
    lang_mode: str = "zh",
) -> None:
    """
    Render 3-6 native KPI metric cards.
    Each item: { "value": str, "label": str, "label_secondary": str|None, "desc": str|None, "desc_secondary": str|None }
    """
    pal = style["palette"]
    gutter = style["grid"]["gutter"]
    n = len(metrics)
    cols = 3 if n in (3, 5, 6) else (4 if n == 4 else min(max(1, n), 3))
    rows = (n + cols - 1) // cols
    row_gap = 0.24

    cw = (box["width"] - gutter * (cols - 1)) / cols
    ch = (box["height"] - row_gap * (rows - 1)) / rows

    for idx, m in enumerate(metrics):
        r = idx // cols
        c = idx % cols
        x = box["left"] + c * (cw + gutter)
        y = box["top"] + r * (ch + row_gap)

        add_rect(
            slide,
            x,
            y,
            cw,
            ch,
            pal["bg_surface"],
            line_hex=pal["divider"],
            line_pt=0.75,
            radius_adj=_card_radius(style),
            name=f"card_bg_kpi_{idx+1}",
        )
        add_rect(slide, x, y, cw, 0.06, pal["brand_primary"], name=f"deco_kpi_top_{idx+1}")

        add_styled_textbox(
            slide,
            x + 0.24,
            y + 0.22,
            cw - 0.48,
            0.70,
            [{"primary": str(m["value"]), "role": "kpi_number", "color": pal["brand_primary"], "bold": True}],
            style,
            lang_mode=lang_mode,
            name=f"node_kpi_val_{idx+1}",
        )

        blocks = [
            {
                "primary": m["label"],
                "secondary": m.get("label_secondary"),
                "role": "card_title",
                "bold": True,
            }
        ]
        if m.get("desc"):
            blocks.append(
                {
                    "primary": m["desc"],
                    "secondary": m.get("desc_secondary"),
                    "role": "body",
                    "color": pal["text_secondary"],
                    "bold": False,
                    "space_before": 6.0,
                }
            )
        add_styled_textbox(
            slide,
            x + 0.24,
            y + 0.98,
            cw - 0.48,
            max(ch - 1.16, 0.6),
            blocks,
            style,
            lang_mode=lang_mode,
            name=f"node_kpi_desc_{idx+1}",
        )


def render_pillar_cards(
    slide,
    box: dict,
    style: dict,
    pillars: list[dict],
    variant: str = "top_bar",
    lang_mode: str = "zh",
) -> None:
    """
    Render 2-4 strictly parallel pillar columns (NO directional arrows).
    Variants:
      - 'top_bar': clean surface card with top accent bar
      - 'split_header': bold brand-filled top block + contrasting bottom surface block
    Each pillar: { "kicker": str|None, "title": str, "title_secondary": str|None,
                   "body": str|None, "body_secondary": str|None, "bullets": list[str]|None }
    """
    pal = style["palette"]
    gutter = style["grid"]["gutter"]
    n = max(1, len(pillars))
    cw = (box["width"] - gutter * (n - 1)) / n
    ch = box["height"]
    rad = _card_radius(style)

    for idx, p in enumerate(pillars):
        x = box["left"] + idx * (cw + gutter)
        y = box["top"]

        if variant == "split_header":
            has_multi = bool(p.get("kicker") or p.get("title_secondary"))
            head_h = min(1.75, ch * 0.38) if has_multi else min(1.08, ch * 0.24)
            add_rect(
                slide,
                x,
                y,
                cw,
                ch,
                pal["bg_surface_alt"],
                line_hex=pal["divider"],
                line_pt=0.75,
                radius_adj=rad,
                name=f"card_bg_pillar_{idx+1}",
            )
            add_rect(
                slide,
                x,
                y,
                cw,
                head_h,
                p.get("header_color") or pal["brand_primary"],
                radius_adj=rad * 0.6,
                name=f"card_bg_pillar_hdr_{idx+1}",
            )
            hdr_left = x + 0.26
            hdr_w = cw - 0.52
            if p.get("icon"):
                ico_sz = 0.44 if has_multi else 0.38
                add_icon(
                    slide,
                    p["icon"],
                    x + 0.24,
                    y + (head_h - ico_sz) / 2.0,
                    ico_sz,
                    color_hex=pal["text_on_brand"],
                    name=f"deco_pillar_ico_{idx+1}",
                )
                hdr_left = x + 0.24 + ico_sz + 0.14
                hdr_w = cw - (hdr_left - x) - 0.24

            hdr_blocks = []
            if p.get("kicker"):
                hdr_blocks.append(
                    {
                        "primary": p["kicker"],
                        "role": "section_kicker",
                        "color": pal["text_on_brand"],
                        "bold": True,
                    }
                )
            hdr_blocks.append(
                {
                    "primary": p["title"],
                    "secondary": p.get("title_secondary"),
                    "role": "card_title",
                    "color": pal["text_on_brand"],
                    "bold": True,
                    "space_before": 6.0 if p.get("kicker") else 0.0,
                }
            )
            add_styled_textbox(
                slide,
                hdr_left,
                y + 0.16,
                hdr_w,
                head_h - 0.32,
                hdr_blocks,
                style,
                lang_mode=lang_mode,
                v_anchor=MSO_ANCHOR.MIDDLE,
                on_brand=True,
                name=f"node_pillar_title_{idx+1}",
            )
            body_y = y + head_h + 0.22
            body_h = ch - head_h - 0.42
        else:
            add_rect(
                slide,
                x,
                y,
                cw,
                ch,
                pal["bg_surface"],
                line_hex=pal["divider"],
                line_pt=0.75,
                radius_adj=rad,
                name=f"card_bg_pillar_{idx+1}",
            )
            add_rect(slide, x, y, cw, 0.07, pal["brand_primary"], name=f"deco_pillar_top_{idx+1}")
            top_blocks = []
            if p.get("kicker"):
                top_blocks.append(
                    {
                        "primary": p["kicker"],
                        "role": "section_kicker",
                        "color": pal["brand_primary"],
                        "bold": True,
                    }
                )
            top_blocks.append(
                {
                    "primary": p["title"],
                    "secondary": p.get("title_secondary"),
                    "role": "card_title",
                    "bold": True,
                    "space_before": 6.0 if p.get("kicker") else 0.0,
                }
            )
            add_styled_textbox(
                slide,
                x + 0.26,
                y + 0.24,
                cw - 0.52,
                1.10,
                top_blocks,
                style,
                lang_mode=lang_mode,
                name=f"node_pillar_title_{idx+1}",
            )
            add_rect(slide, x + 0.26, y + 1.42, cw - 0.52, 0.015, pal["divider"], name=f"deco_pillar_div_{idx+1}")
            body_y = y + 1.58
            body_h = ch - 1.82

        body_blocks = []
        if p.get("body"):
            body_blocks.append(
                {
                    "primary": p["body"],
                    "secondary": p.get("body_secondary"),
                    "role": "body",
                    "color": pal["text_secondary"],
                }
            )
        if p.get("bullets"):
            for bi, b in enumerate(p["bullets"]):
                body_blocks.append(
                    {
                        "primary": b,
                        "role": "body",
                        "color": pal["text_primary"],
                        "bold": False,
                        "space_before": 6.0 if (bi > 0 or body_blocks) else 0.0,
                    }
                )
        if body_blocks:
            add_styled_textbox(
                slide,
                x + 0.26,
                body_y,
                cw - 0.52,
                max(body_h, 0.8),
                body_blocks,
                style,
                lang_mode=lang_mode,
                name=f"node_pillar_body_{idx+1}",
            )


def render_process_flow(
    slide,
    box: dict,
    style: dict,
    steps: list[dict],
    lang_mode: str = "zh",
) -> None:
    """
    Render 3-5 sequential steps connected by native right-arrow shapes.
    Each step: { "step_label": str|None, "title": str, "title_secondary": str|None, "desc": str, "desc_secondary": str|None }
    """
    pal = style["palette"]
    n = max(1, len(steps))
    arrow_w = 0.26
    arrow_gap = 0.10
    total_arrow_span = (arrow_w + arrow_gap * 2) * (n - 1)
    cw = (box["width"] - total_arrow_span) / n
    ch = box["height"]
    rad = _card_radius(style)

    for idx, st in enumerate(steps):
        x = box["left"] + idx * (cw + arrow_w + arrow_gap * 2)
        y = box["top"]

        add_rect(
            slide,
            x,
            y,
            cw,
            ch,
            pal["bg_surface"],
            line_hex=pal["divider"],
            line_pt=0.75,
            radius_adj=rad,
            name=f"card_bg_step_{idx+1}",
        )
        step_txt = st.get("step_label") or f"STEP {idx+1}"
        badge_w = min(max(1.10, 0.36 + len(step_txt) * 0.105), cw - 0.44)
        badge = add_rect(
            slide,
            x + 0.22,
            y + 0.24,
            badge_w,
            0.34,
            pal["brand_primary"],
            radius_adj=0.18,
            name=f"deco_step_badge_{idx+1}",
        )
        add_styled_textbox(
            slide,
            x + 0.22,
            y + 0.24,
            badge_w,
            0.34,
            [{"primary": step_txt, "role": "section_kicker", "color": pal["text_on_brand"], "bold": True}],
            style,
            lang_mode=lang_mode,
            align=PP_ALIGN.CENTER,
            v_anchor=MSO_ANCHOR.MIDDLE,
            on_brand=True,
            name=f"node_step_kicker_{idx+1}",
        )

        blocks = [
            {
                "primary": st["title"],
                "secondary": st.get("title_secondary"),
                "role": "card_title",
                "bold": True,
            }
        ]
        if st.get("desc"):
            blocks.append(
                {
                    "primary": st["desc"],
                    "secondary": st.get("desc_secondary"),
                    "role": "body",
                    "color": pal["text_secondary"],
                    "space_before": 8.0,
                }
            )
        add_styled_textbox(
            slide,
            x + 0.22,
            y + 0.78,
            cw - 0.44,
            ch - 1.0,
            blocks,
            style,
            lang_mode=lang_mode,
            name=f"node_step_body_{idx+1}",
        )

        if idx < n - 1:
            ax = x + cw + arrow_gap
            ay = y + ch * 0.46
            arr = slide.shapes.add_shape(
                MSO_SHAPE.RIGHT_ARROW, Inches(ax), Inches(ay), Inches(arrow_w), Inches(0.24)
            )
            arr.name = f"deco_flow_arrow_{idx+1}"
            arr.fill.solid()
            arr.fill.fore_color.rgb = hex_to_rgb(pal["brand_primary"])
            arr.line.fill.background()
            for eff in list(arr._element.spPr.findall("{http://schemas.openxmlformats.org/drawingml/2006/main}effectLst")):
                arr._element.spPr.remove(eff)


def render_flywheel_loop(
    slide,
    box: dict,
    style: dict,
    stages: list[dict],
    center_label: str | None = None,
    center_secondary: str | None = None,
    lang_mode: str = "zh",
) -> None:
    """
    Render 3-5 cyclic causal stages arranged around a circular ring with directional connectors.
    Each stage: { "title": str, "title_secondary": str|None, "desc": str|None }
    """
    pal = style["palette"]
    n = max(3, len(stages))
    cx = box["left"] + box["width"] / 2.0
    cy = box["top"] + box["height"] / 2.0
    ring_r = min(box["width"] * 0.28, box["height"] * 0.34)

    # Dashed circular guide ring behind nodes
    ring = add_rect(
        slide,
        cx - ring_r,
        cy - ring_r,
        ring_r * 2,
        ring_r * 2,
        fill_hex=None,
        line_hex=pal["divider"],
        line_pt=2.5,
        oval=True,
        name="deco_flywheel_ring",
    )

    if center_label:
        hub_r = ring_r * 0.52
        add_rect(
            slide,
            cx - hub_r,
            cy - hub_r,
            hub_r * 2,
            hub_r * 2,
            fill_hex=pal["brand_primary"],
            oval=True,
            name="card_bg_flywheel_hub",
        )
        add_styled_textbox(
            slide,
            cx - hub_r + 0.14,
            cy - hub_r + 0.14,
            hub_r * 2 - 0.28,
            hub_r * 2 - 0.28,
            [{"primary": center_label, "secondary": center_secondary, "role": "card_title", "color": pal["text_on_brand"], "bold": True}],
            style,
            lang_mode=lang_mode,
            align=PP_ALIGN.CENTER,
            v_anchor=MSO_ANCHOR.MIDDLE,
            on_brand=True,
            name="node_flywheel_hub",
        )

    card_w = min(2.75, box["width"] * 0.26)
    card_h = min(1.38, box["height"] * 0.30)
    rad = _card_radius(style)

    for idx, st in enumerate(stages):
        angle = -math.pi / 2 + (2 * math.pi * idx) / n
        nx = cx + ring_r * math.cos(angle)
        ny = cy + ring_r * math.sin(angle)
        x = max(box["left"], min(box["left"] + box["width"] - card_w, nx - card_w / 2.0))
        y = max(box["top"], min(box["top"] + box["height"] - card_h, ny - card_h / 2.0))

        add_rect(
            slide,
            x,
            y,
            card_w,
            card_h,
            pal["bg_surface"],
            line_hex=pal["brand_primary"],
            line_pt=1.25,
            radius_adj=rad,
            name=f"card_bg_cycle_{idx+1}",
        )
        blocks = [{"primary": st["title"], "secondary": st.get("title_secondary"), "role": "card_title", "bold": True}]
        if st.get("desc"):
            blocks.append({"primary": st["desc"], "role": "caption", "color": pal["text_secondary"], "space_before": 4.0})
        add_styled_textbox(
            slide,
            x + 0.18,
            y + 0.16,
            card_w - 0.36,
            card_h - 0.32,
            blocks,
            style,
            lang_mode=lang_mode,
            align=PP_ALIGN.CENTER,
            v_anchor=MSO_ANCHOR.MIDDLE,
            name=f"node_cycle_{idx+1}",
        )

        # Small directional chevron halfway to next node along the ring
        mid_ang = angle + math.pi / n
        mx = cx + ring_r * math.cos(mid_ang)
        my = cy + ring_r * math.sin(mid_ang)
        dot = slide.shapes.add_shape(MSO_SHAPE.CHEVRON, Inches(mx - 0.11), Inches(my - 0.11), Inches(0.22), Inches(0.22))
        dot.name = f"deco_cycle_dir_{idx+1}"
        dot.rotation = math.degrees(mid_ang + math.pi / 2)
        dot.fill.solid()
        dot.fill.fore_color.rgb = hex_to_rgb(pal["brand_primary"])
        dot.line.fill.background()


def render_timeline(
    slide,
    box: dict,
    style: dict,
    milestones: list[dict],
    lang_mode: str = "zh",
) -> None:
    """
    Render 3-6 chronological milestones along a horizontal timeline axis.
    Each milestone: { "date": str, "title": str, "title_secondary": str|None, "desc": str|None }
    """
    pal = style["palette"]
    n = max(1, len(milestones))
    axis_y = box["top"] + box["height"] * 0.48
    add_rect(slide, box["left"] + 0.20, axis_y, box["width"] - 0.40, 0.04, pal["divider"], name="deco_timeline_axis")

    gutter = 0.20
    slot_w = (box["width"] - gutter * (n - 1)) / n
    rad = _card_radius(style)

    for idx, ms in enumerate(milestones):
        sx = box["left"] + idx * (slot_w + gutter)
        cx = sx + slot_w / 2.0
        above = (idx % 2 == 0)

        add_rect(
            slide,
            cx - 0.11,
            axis_y - 0.09,
            0.22,
            0.22,
            pal["brand_primary"],
            line_hex=pal["bg_canvas"],
            line_pt=2.0,
            oval=True,
            name=f"deco_timeline_dot_{idx+1}",
        )

        card_h = box["height"] * 0.39
        cy = (axis_y - 0.24 - card_h) if above else (axis_y + 0.26)
        stem_y = cy + card_h if above else axis_y + 0.13
        stem_h = abs((axis_y - 0.09) - (cy + card_h)) if above else abs(cy - (axis_y + 0.13))
        if stem_h > 0.02:
            add_rect(slide, cx - 0.01, min(stem_y, axis_y), 0.02, stem_h, pal["brand_primary"], name=f"deco_tl_stem_{idx+1}")

        add_rect(
            slide,
            sx,
            cy,
            slot_w,
            card_h,
            pal["bg_surface"],
            line_hex=pal["divider"],
            line_pt=0.75,
            radius_adj=rad,
            name=f"card_bg_tl_{idx+1}",
        )
        blocks = [
            {"primary": ms["date"], "role": "section_kicker", "color": pal["brand_primary"], "bold": True},
            {"primary": ms["title"], "secondary": ms.get("title_secondary"), "role": "card_title", "bold": True, "space_before": 4.0},
        ]
        if ms.get("desc"):
            blocks.append({"primary": ms["desc"], "role": "body", "color": pal["text_secondary"], "space_before": 4.0})

        add_styled_textbox(
            slide,
            sx + 0.18,
            cy + 0.16,
            slot_w - 0.36,
            card_h - 0.32,
            blocks,
            style,
            lang_mode=lang_mode,
            name=f"node_tl_{idx+1}",
        )


def render_quadrant_matrix(
    slide,
    box: dict,
    style: dict,
    quadrants: list[dict],
    x_label: str | None = None,
    y_label: str | None = None,
    lang_mode: str = "zh",
) -> None:
    """
    Render a 2x2 matrix with up to 4 native rounded cards.
    Each quadrant: { "kicker": str|None, "title": str, "title_secondary": str|None, "body": str, "body_secondary": str|None }
    """
    pal = style["palette"]
    y_pad = 0.36 if y_label else 0.0
    x_pad = 0.32 if x_label else 0.0
    grid_x = box["left"] + y_pad
    grid_y = box["top"]
    grid_w = box["width"] - y_pad
    grid_h = box["height"] - x_pad

    if y_label:
        add_styled_textbox(
            slide,
            box["left"],
            grid_y + grid_h * 0.35,
            y_pad - 0.04,
            1.4,
            [{"primary": y_label, "role": "caption", "color": pal["brand_primary"], "bold": True}],
            style,
            lang_mode=lang_mode,
            align=PP_ALIGN.CENTER,
            name="node_matrix_ylabel",
        )
    if x_label:
        add_styled_textbox(
            slide,
            grid_x,
            grid_y + grid_h + 0.06,
            grid_w,
            0.26,
            [{"primary": x_label, "role": "caption", "color": pal["brand_primary"], "bold": True}],
            style,
            lang_mode=lang_mode,
            align=PP_ALIGN.CENTER,
            name="node_matrix_xlabel",
        )

    gap = 0.22
    cw = (grid_w - gap) / 2.0
    ch = (grid_h - gap) / 2.0
    rad = _card_radius(style)

    for idx, q in enumerate(quadrants[:4]):
        r = idx // 2
        c = idx % 2
        x = grid_x + c * (cw + gap)
        y = grid_y + r * (ch + gap)

        add_rect(
            slide,
            x,
            y,
            cw,
            ch,
            pal["bg_surface"],
            line_hex=pal["divider"],
            line_pt=0.75,
            radius_adj=rad,
            name=f"card_bg_quad_{idx+1}",
        )
        add_rect(slide, x, y, 0.07, ch, pal["brand_primary"], name=f"deco_quad_bar_{idx+1}")

        text_x = x + 0.28
        text_y = y + 0.22
        text_w = cw - 0.50
        if q.get("icon"):
            add_icon_badge(
                slide,
                q["icon"],
                x + 0.26,
                y + 0.22,
                0.44,
                bg_hex=pal["brand_primary"],
                icon_hex=pal["text_on_brand"],
                name_prefix=f"deco_quad_badge_{idx+1}",
            )
            text_x = x + 0.84
            text_w = cw - 1.06

        blocks = []
        if q.get("kicker"):
            blocks.append({"primary": q["kicker"], "role": "section_kicker", "color": pal["brand_primary"], "bold": True})
        blocks.append(
            {
                "primary": q["title"],
                "secondary": q.get("title_secondary"),
                "role": "card_title",
                "bold": True,
                "space_before": 4.0 if q.get("kicker") else 0.0,
            }
        )
        if q.get("body"):
            blocks.append(
                {
                    "primary": q["body"],
                    "secondary": q.get("body_secondary"),
                    "role": "body",
                    "color": pal["text_secondary"],
                    "space_before": 8.0,
                }
            )
        add_styled_textbox(
            slide,
            text_x,
            text_y,
            text_w,
            ch - 0.42,
            blocks,
            style,
            lang_mode=lang_mode,
            name=f"node_quad_{idx+1}",
        )


def render_funnel_pyramid(
    slide,
    box: dict,
    style: dict,
    tiers: list[dict],
    lang_mode: str = "zh",
) -> None:
    """
    Render 3-5 hierarchical or funnel tiers (top widest bar -> bottom narrowest bar + right annotations).
    Each tier: { "title": str, "title_secondary": str|None, "desc": str|None, "desc_secondary": str|None }
    """
    pal = style["palette"]
    series = pal["chart_series"]
    n = max(2, len(tiers))
    funnel_w = box["width"] * 0.50
    note_x = box["left"] + funnel_w + 0.36
    note_w = box["width"] - funnel_w - 0.36
    row_gap = 0.16
    row_h = (box["height"] - row_gap * (n - 1)) / n

    for idx, t in enumerate(tiers):
        frac = 1.0 - idx * (0.50 / max(n - 1, 1))
        bar_w = funnel_w * frac
        bx = box["left"] + (funnel_w - bar_w) / 2.0
        by = box["top"] + idx * (row_h + row_gap)
        col = series[idx % len(series)]

        add_rect(
            slide,
            bx,
            by,
            bar_w,
            row_h,
            col,
            radius_adj=0.06,
            name=f"card_bg_funnel_{idx+1}",
        )
        add_styled_textbox(
            slide,
            bx + 0.14,
            by + 0.08,
            bar_w - 0.28,
            row_h - 0.16,
            [{"primary": t["title"], "secondary": t.get("title_secondary"), "role": "card_title", "color": pal["text_on_brand"], "bold": True}],
            style,
            lang_mode=lang_mode,
            align=PP_ALIGN.CENTER,
            v_anchor=MSO_ANCHOR.MIDDLE,
            on_brand=True,
            name=f"node_funnel_tier_{idx+1}",
        )
        if t.get("desc"):
            add_styled_textbox(
                slide,
                note_x,
                by + 0.08,
                note_w,
                row_h - 0.16,
                [{"primary": t["desc"], "secondary": t.get("desc_secondary"), "role": "body", "color": pal["text_primary"]}],
                style,
                lang_mode=lang_mode,
                v_anchor=MSO_ANCHOR.MIDDLE,
                name=f"node_funnel_desc_{idx+1}",
            )


# ---------------------------------------------------------------------------
# 3. Native Data-Driven OOXML Chart (Editable via PowerPoint "Edit Data")
# ---------------------------------------------------------------------------

def render_donut_metrics(
    slide,
    box: dict,
    style: dict,
    items: list[dict],
    lang_mode: str = "zh",
) -> None:
    """
    Render 2-4 true PowerPoint native Doughnut charts (XL_CHART_TYPE.DOUGHNUT + embedded .xlsx).
    Supports right-click -> 'Edit Data' in PowerPoint with automatic visual redraw!
    Each item: { "label": str, "label_secondary": str|None, "value": float, "total": float(100),
                 "display_text": str|None, "desc": str|None, "desc_secondary": str|None }
    """
    pal = style["palette"]
    n = max(1, len(items))
    gutter = style["grid"]["gutter"]
    cw = (box["width"] - gutter * (n - 1)) / n
    ch = box["height"]

    for idx, it in enumerate(items):
        x = box["left"] + idx * (cw + gutter)
        y = box["top"]
        val = float(it.get("value", 50))
        total = max(float(it.get("total", 100)), val, 1e-6)
        rem = max(0.0, total - val)

        add_rect(
            slide,
            x,
            y,
            cw,
            ch,
            pal["bg_surface"],
            line_hex=pal["divider"],
            line_pt=0.75,
            radius_adj=_card_radius(style),
            name=f"card_bg_donut_{idx+1}",
        )

        chart_sz = min(cw - 0.44, ch * 0.56, 2.55)
        cx = x + (cw - chart_sz) / 2.0
        cy = y + 0.22

        chart_data = CategoryChartData()
        chart_data.categories = [it["label"], "Remaining"]
        chart_data.add_series(it["label"], (val, rem))

        gf = slide.shapes.add_chart(
            XL_CHART_TYPE.DOUGHNUT,
            Inches(cx),
            Inches(cy),
            Inches(chart_sz),
            Inches(chart_sz),
            chart_data,
        )
        gf.name = f"chart_donut_{idx+1}"
        chart = gf.chart
        chart.has_legend = False
        chart.has_title = False
        try:
            plot = chart.plots[0]
            plot.has_data_labels = False
            ser = plot.series[0]
            pt0 = ser.points[0]
            pt0.format.fill.solid()
            pt0.format.fill.fore_color.rgb = hex_to_rgb(pal["brand_primary"])
            pt1 = ser.points[1]
            pt1.format.fill.solid()
            pt1.format.fill.fore_color.rgb = hex_to_rgb(pal["divider"])
        except Exception:
            pass

        disp = it.get("display_text") or (f"{val:.0f}%" if abs(total - 100.0) < 1e-3 else f"{val:g}")
        add_styled_textbox(
            slide,
            cx + chart_sz * 0.22,
            cy + chart_sz * 0.34,
            chart_sz * 0.56,
            chart_sz * 0.32,
            [{"primary": disp, "role": "card_title", "size": 20, "color": pal["text_primary"], "bold": True}],
            style,
            lang_mode=lang_mode,
            align=PP_ALIGN.CENTER,
            v_anchor=MSO_ANCHOR.MIDDLE,
            name=f"node_donut_val_{idx+1}",
        )

        cap_y = cy + chart_sz + 0.14
        cap_blocks = [
            {
                "primary": it["label"],
                "secondary": it.get("label_secondary"),
                "role": "card_title",
                "bold": True,
            }
        ]
        if it.get("desc"):
            cap_blocks.append(
                {
                    "primary": it["desc"],
                    "secondary": it.get("desc_secondary"),
                    "role": "body",
                    "color": pal["text_secondary"],
                    "space_before": 5.0,
                }
            )
        add_styled_textbox(
            slide,
            x + 0.22,
            cap_y,
            cw - 0.44,
            max(ch - (cap_y - y) - 0.18, 0.7),
            cap_blocks,
            style,
            lang_mode=lang_mode,
            align=PP_ALIGN.CENTER,
            name=f"node_donut_lbl_{idx+1}",
        )


# ---------------------------------------------------------------------------
# 4. Signature XPLOPLO Visual Primitives (Photo Modules, Icon Lists, Split Hero)
# ---------------------------------------------------------------------------

def render_photo_module_cards(
    slide,
    box: dict,
    style: dict,
    modules: list[dict],
    lang_mode: str = "zh",
    fit_mode: str = "contain",
) -> None:
    """
    Signature XPLOPLO 2-3 vertical photo+color-block modules (inspired by v15/slide_09.png).
    Each module has:
      { "image": bytes|path, "icon": str|None, "title": str, "title_secondary": str|None,
        "body": str|None, "body_secondary": str|None }
    fit_mode: 'contain' (zero clipping for product/3D renders) or 'cover' (ImageOps.fit for full-bleed photos).
    """
    pal = style["palette"]
    gutter = style["grid"]["gutter"]
    n = max(1, len(modules))
    cw = (box["width"] - gutter * (n - 1)) / n
    ch = box["height"]

    has_body = any(m.get("body") for m in modules)
    photo_h = ch * (0.54 if has_body else 0.85)
    band_h = ch - photo_h
    band_y = box["top"] + photo_h

    for idx, mod in enumerate(modules):
        x = box["left"] + idx * (cw + gutter)
        y = box["top"]

        add_rect(
            slide,
            x,
            y,
            cw,
            photo_h,
            pal["bg_surface"],
            line_hex=pal["divider"],
            line_pt=0.75,
            name=f"card_bg_mod_img_{idx+1}",
        )
        if fit_mode == "cover":
            add_fitted_picture(slide, mod["image"], x, y, cw, photo_h, name=f"photo_mod_{idx+1}")
        else:
            add_contained_picture(slide, mod["image"], x, y, cw, photo_h, pad=0.18, name=f"photo_mod_{idx+1}")

        add_rect(
            slide,
            x,
            band_y,
            cw,
            band_h,
            pal["brand_primary"],
            name=f"card_bg_mod_band_{idx+1}",
        )

        title_x = x + 0.24
        title_w = cw - 0.48
        if mod.get("icon"):
            ico_sz = 0.28 if not has_body else 0.36
            ico_y = band_y + (0.24 if has_body else (band_h - ico_sz) / 2.0)
            add_icon(
                slide,
                mod["icon"],
                x + 0.24,
                ico_y,
                ico_sz,
                color_hex=pal["text_on_brand"],
                name=f"deco_mod_ico_{idx+1}",
            )
            title_x = x + 0.24 + ico_sz + 0.14
            title_w = cw - (title_x - x) - 0.22

        title_y = band_y + (0.20 if has_body else 0.08)
        title_h = 0.56 if has_body else (band_h - 0.16)
        add_styled_textbox(
            slide,
            title_x,
            title_y,
            title_w,
            title_h,
            [{"primary": mod["title"], "secondary": mod.get("title_secondary"), "role": "card_title", "size": 12.0 if not has_body else None, "color": pal["text_on_brand"], "bold": True}],
            style,
            lang_mode=lang_mode,
            v_anchor=MSO_ANCHOR.MIDDLE if not has_body else MSO_ANCHOR.TOP,
            on_brand=True,
            name=f"node_mod_title_{idx+1}",
        )

        if mod.get("body"):
            rule_y = band_y + 0.84
            add_rect(slide, x + 0.24, rule_y, cw - 0.48, 0.012, "#80CCF0", name=f"deco_mod_div_{idx+1}")
            add_styled_textbox(
                slide,
                x + 0.24,
                rule_y + 0.14,
                cw - 0.48,
                max(band_h - (rule_y - band_y) - 0.28, 0.5),
                [{"primary": mod["body"], "secondary": mod.get("body_secondary"), "role": "body", "color": pal["text_on_brand"], "bold": False}],
                style,
                lang_mode=lang_mode,
                on_brand=True,
                name=f"node_mod_body_{idx+1}",
            )


def render_icon_feature_list(
    slide,
    box: dict,
    style: dict,
    items: list[dict],
    on_brand: bool = False,
    badge_bg_hex: str | None = None,
    badge_ring_hex: str | None = None,
    lang_mode: str = "zh",
) -> None:
    """
    Render vertical stack of crisp circular icon-badged rows with hairline dividers
    (inspired by v12/slide_38.png and v12/slide_02.png).
    Each item: { "icon": str, "title": str, "title_secondary": str|None, "desc": str|None, "desc_secondary": str|None }
    """
    pal = style["palette"]
    n = max(1, len(items))
    row_gap = 0.14
    row_h = (box["height"] - row_gap * (n - 1)) / n
    badge_d = min(0.56, row_h * 0.72)

    for idx, it in enumerate(items):
        y = box["top"] + idx * (row_h + row_gap)
        bg = badge_bg_hex if badge_bg_hex is not None else (None if on_brand else pal["brand_primary"])
        ring = badge_ring_hex if badge_ring_hex is not None else (pal["text_on_brand"] if on_brand else None)
        ico_col = pal["text_on_brand"] if (on_brand or bg) else pal["brand_primary"]

        add_icon_badge(
            slide,
            it.get("icon", "sparkles"),
            box["left"],
            y + (row_h - badge_d) / 2.0,
            badge_d,
            bg_hex=bg,
            icon_hex=ico_col,
            ring_hex=ring,
            name_prefix=f"deco_feat_badge_{idx+1}",
        )

        blocks = [
            {
                "primary": it["title"],
                "secondary": it.get("title_secondary"),
                "role": "card_title",
                "color": pal["text_on_brand"] if on_brand else pal["text_primary"],
                "bold": True,
            }
        ]
        if it.get("desc"):
            blocks.append(
                {
                    "primary": it["desc"],
                    "secondary": it.get("desc_secondary"),
                    "role": "body",
                    "color": "#DCEEF9" if on_brand else pal["text_secondary"],
                    "space_before": 4.0,
                }
            )

        tx = box["left"] + badge_d + 0.20
        tw = box["width"] - (badge_d + 0.20)
        add_styled_textbox(
            slide,
            tx,
            y + 0.04,
            tw,
            row_h - 0.08,
            blocks,
            style,
            lang_mode=lang_mode,
            v_anchor=MSO_ANCHOR.MIDDLE,
            on_brand=on_brand,
            name=f"node_feat_{idx+1}",
        )
        if idx < n - 1:
            div_col = "#5BB8E8" if on_brand else pal["divider"]
            add_rect(slide, box["left"], y + row_h + row_gap * 0.48, box["width"], 0.012, div_col, name=f"deco_feat_div_{idx+1}")


def render_split_hero_dashboard(
    slide,
    style: dict,
    left_title: str,
    left_title_secondary: str | None = None,
    left_subtitle: str | None = None,
    left_icon: str | None = "shield",
    left_width_frac: float = 0.34,
    footer_text: str | None = None,
    lang_mode: str = "zh",
) -> dict:
    """
    Signature XPLOPLO full-height brand panel on the left + airy white workspace on the right
    (inspired by v12/slide_02.png and v12/slide_38.png).
    Returns right-side content bounding box {left, top, width, height}.
    """
    pal = style["palette"]
    sw = style["canvas"]["width_in"]
    sh_h = style["canvas"]["height_in"]
    ml = style["grid"]["margin_left"]
    mr = style["grid"]["margin_right"]

    set_slide_background(slide, pal["bg_canvas"])
    add_ambient_glow(slide, style)

    left_w = sw * left_width_frac
    add_rect(slide, 0.0, 0.0, left_w, sh_h, pal["brand_primary"], name="card_bg_split_left")

    cur_y = 1.65
    if left_icon:
        add_icon_badge(
            slide,
            left_icon,
            ml,
            cur_y,
            0.76,
            bg_hex=None,
            icon_hex=pal["text_on_brand"],
            ring_hex=pal["text_on_brand"],
            ring_pt=2.0,
            name_prefix="deco_split_hero_ico",
        )
        cur_y += 1.05

    title_h = 1.45 if len(left_title) > 10 else 0.72
    add_styled_textbox(
        slide,
        ml,
        cur_y,
        left_w - ml - 0.42,
        title_h,
        [
            {
                "primary": left_title,
                "secondary": left_title_secondary,
                "role": "cover_title",
                "size": 30 if lang_mode == "zh" else 28,
                "color": pal["text_on_brand"],
                "bold": True,
            }
        ],
        style,
        lang_mode=lang_mode,
        on_brand=True,
        name="title_split_hero",
    )
    if left_subtitle:
        add_styled_textbox(
            slide,
            ml,
            cur_y + title_h + 0.14,
            left_w - ml - 0.42,
            1.40,
            [
                {
                    "primary": left_subtitle,
                    "role": "body",
                    "color": "#E2F1FC",
                    "bold": False,
                }
            ],
            style,
            lang_mode=lang_mode,
            on_brand=True,
            name="body_split_subtitle",
        )

    if footer_text:
        add_styled_textbox(
            slide,
            ml,
            style["grid"]["footer_top"],
            left_w - ml - 0.32,
            0.26,
            [{"primary": footer_text, "role": "caption", "color": "#DCEEF9", "bold": False}],
            style,
            lang_mode=lang_mode,
            on_brand=True,
            name="footer_bar",
        )

    rx = left_w + 0.48
    rw = sw - rx - mr
    ry = 0.62
    rh = sh_h - ry - 0.68
    return {"left": rx, "top": ry, "width": rw, "height": rh}


def render_compact_notice(
    slide,
    left_in: float,
    top_in: float,
    w_in: float,
    h_in: float,
    text: str,
    style: dict,
    icon: str = "shield_alert",
    on_brand: bool = False,
    lang_mode: str = "zh",
    name_prefix: str = "node_notice",
) -> None:
    """Render a sleek compact notice/safety strip (<= 0.56" height, 8.5-9.0pt refined text)."""
    pal = style["palette"]
    if on_brand:
        bg_col, line_col, badge_bg, ico_col, ring_col, txt_col = (
            pal["brand_secondary"],
            "#5BB8E8",
            None,
            "#FDE68A",
            "#FDE68A",
            "#F8FAFC",
        )
    else:
        bg_col, line_col, badge_bg, ico_col, ring_col, txt_col = (
            "#FFF9F2",
            "#FDBA74",
            "#EA580C",
            "#FFFFFF",
            None,
            "#9A3412",
        )

    add_rect(
        slide,
        left_in,
        top_in,
        w_in,
        h_in,
        bg_col,
        line_hex=line_col,
        line_pt=0.65,
        radius_adj=0.05,
        name=f"card_bg_{name_prefix}",
    )
    ico_d = min(0.28, h_in * 0.58)
    add_icon_badge(
        slide,
        icon,
        left_in + 0.16,
        top_in + (h_in - ico_d) / 2.0,
        ico_d,
        bg_hex=badge_bg,
        icon_hex=ico_col,
        ring_hex=ring_col,
        ring_pt=1.0,
        name_prefix=f"deco_{name_prefix}_ico",
    )
    add_styled_textbox(
        slide,
        left_in + 0.16 + ico_d + 0.12,
        top_in + 0.05,
        w_in - (0.30 + ico_d + 0.12),
        h_in - 0.10,
        [{"primary": text, "role": "caption", "size": 8.8, "color": txt_col, "bold": False}],
        style,
        lang_mode=lang_mode,
        v_anchor=MSO_ANCHOR.MIDDLE,
        on_brand=on_brand,
        name=name_prefix,
    )


def render_horizontal_spec_strip(
    slide,
    box: dict,
    style: dict,
    items: list[str],
    heading: str | None = None,
    icons: tuple[str, ...] = ("layers", "sparkles", "check_circle"),
    lang_mode: str = "zh",
) -> None:
    """Render 2-3 compact horizontal icon-badged spec columns below panoramic hero imagery."""
    pal = style["palette"]
    n = max(1, len(items))
    gutter = 0.22
    top_y = box["top"]
    rem_h = box["height"]

    if heading:
        add_styled_textbox(
            slide,
            box["left"],
            top_y,
            2.60,
            0.24,
            [{"primary": heading, "role": "section_kicker", "size": 10.0, "color": pal["brand_primary"], "bold": True}],
            style,
            lang_mode=lang_mode,
            name="node_spec_heading",
        )
        top_y += 0.28
        rem_h = max(rem_h - 0.28, 0.72)

    cw = (box["width"] - gutter * (n - 1)) / n
    ico_d = min(0.32, rem_h * 0.42)
    for idx, txt in enumerate(items):
        cx = box["left"] + idx * (cw + gutter)
        add_rect(
            slide,
            cx,
            top_y,
            cw,
            rem_h,
            pal["bg_surface"],
            line_hex=pal["divider"],
            line_pt=0.65,
            radius_adj=0.04,
            name=f"card_bg_hspec_{idx+1}",
        )
        add_icon_badge(
            slide,
            icons[idx % len(icons)],
            cx + 0.18,
            top_y + (rem_h - ico_d) / 2.0,
            ico_d,
            bg_hex=pal["brand_primary"],
            icon_hex=pal["text_on_brand"],
            name_prefix=f"deco_hspec_ico_{idx+1}",
        )
        add_styled_textbox(
            slide,
            cx + 0.18 + ico_d + 0.14,
            top_y + 0.10,
            cw - (0.34 + ico_d + 0.14),
            rem_h - 0.20,
            [{"primary": txt, "role": "body", "size": 9.4, "color": pal["text_primary"], "bold": False}],
            style,
            lang_mode=lang_mode,
            v_anchor=MSO_ANCHOR.MIDDLE,
            name=f"node_spec_item_{idx+1}",
        )


# ---------------------------------------------------------------------------
# Center-Focal Card Engines & Unified Aspect-Routed Product Showcases (v6)
# ---------------------------------------------------------------------------

def render_center_donut_cards(
    slide,
    box: dict,
    style: dict,
    categories: list[dict],
    center_kpi_text: str,
    series_name: str = "Overview",
    first_slice_deg: int | None = None,
    hole_size_pct: int = 54,
    card_fill: str = "#F2F6FA",
    card_line: str = "#DCE7F2",
    lang_mode: str = "zh",
) -> None:
    """
    Centered native <c:chart> Doughnut (`center_kpi_text` inside hole) flanked by soft
    rectangular cards (ZERO pointer lines). Each dict in `categories`:
      { "title": str, "value": int|float, "items": list[str], "icon": str, "color": str }
    For 3 categories (`A`, `B`, `C`), aligns Doughnut sectors `[A, C, B]` starting at `295°`
    so colored arcs face Left-Top (`A`), Right (`C`), and Left-Bottom (`B`) while preserving
    `A -> B -> C` XML textbox order for strict copy auditing.
    """
    pal = style["palette"]
    cx = box["left"] + box["width"] / 2.0
    cy = box["top"] + box["height"] / 2.0 + 0.08
    ch_sz = min(3.46, box["height"] * 0.72)

    add_rect(
        slide,
        cx - (ch_sz + 0.28) / 2.0,
        cy - (ch_sz + 0.28) / 2.0,
        ch_sz + 0.28,
        ch_sz + 0.28,
        fill_hex=None,
        line_hex="#DCE9F5",
        line_pt=1.25,
        oval=True,
        name="deco_donut_halo",
    )

    n = len(categories)
    if n == 3 and first_slice_deg is None:
        chart_cats = [categories[0], categories[2], categories[1]]
        eff_first_deg = 295
    else:
        chart_cats = categories
        eff_first_deg = 270 if first_slice_deg is None else first_slice_deg

    ch_data = CategoryChartData()
    ch_data.categories = [c["title"] for c in chart_cats]
    ch_data.add_series(series_name, tuple(c.get("value", len(c.get("items", [])) or 1) for c in chart_cats))
    gf = slide.shapes.add_chart(
        XL_CHART_TYPE.DOUGHNUT,
        Inches(cx - ch_sz / 2.0),
        Inches(cy - ch_sz / 2.0),
        Inches(ch_sz),
        Inches(ch_sz),
        ch_data,
    )
    gf.name = "chart_center_donut"
    slice_cols = [c.get("color", pal["brand_primary"]) for c in chart_cats]
    configure_doughnut_chart(gf, first_slice_deg=eff_first_deg, hole_size_pct=hole_size_pct, slice_colors=slice_cols)

    add_styled_textbox(
        slide,
        cx - 0.78,
        cy - 0.26,
        1.56,
        0.52,
        [{"primary": center_kpi_text, "role": "kpi_number", "size": 25, "color": pal["text_primary"], "bold": True}],
        style,
        lang_mode=lang_mode,
        align=PP_ALIGN.CENTER,
        v_anchor=MSO_ANCHOR.MIDDLE,
        name="node_center_kpi",
    )

    card_w = min(3.68, (box["width"] - ch_sz - 1.0) / 2.0)
    left_x = box["left"]
    right_x = box["left"] + box["width"] - card_w

    if n == 3:
        slots = [
            (left_x, box["top"] + 0.04, 2.08),
            (left_x, box["top"] + 0.04 + 2.08 + 0.24, 2.74),
            (right_x, cy - 1.18, 2.36),
        ]
    else:
        slots = []
        row_h = min(2.26, (box["height"] - 0.36) / 2.0)
        for idx in range(n):
            col = idx % 2
            row = idx // 2
            slots.append((left_x if col == 0 else right_x, box["top"] + 0.08 + row * (row_h + 0.28), row_h))

    for idx, (cat, (sx, sy, sh_h)) in enumerate(zip(categories, slots), 1):
        accent = cat.get("color", pal["brand_primary"])
        add_rect(slide, sx, sy, card_w, sh_h, card_fill, line_hex=card_line, line_pt=0.95, radius_adj=0.03, name=f"card_bg_cdc_{idx}")
        add_rect(slide, sx + 0.16, sy + 0.14, 0.36, 0.038, accent, name=f"deco_cdc_bar_{idx}")
        add_icon_badge(slide, cat.get("icon", "blocks"), sx + 0.18, sy + 0.28, 0.28, bg_hex=accent, icon_hex="#FFFFFF", name_prefix=f"deco_cdc_ico_{idx}")
        add_styled_textbox(
            slide,
            sx + 0.54,
            sy + 0.28,
            card_w - 0.72,
            0.28,
            [{"primary": cat["title"], "role": "card_title", "size": 12.8, "color": pal["text_primary"], "bold": True}],
            style,
            lang_mode=lang_mode,
            v_anchor=MSO_ANCHOR.MIDDLE,
            name=f"node_pillar_title_{idx}",
        )
        items = cat.get("items", [])
        b_gap = 5.0 if len(items) >= 6 else 6.0
        blocks = [
            {"primary": ln, "role": "body", "size": 9.6, "color": "#334155", "bold": False, "space_before": b_gap if bi > 0 else 0.0}
            for bi, ln in enumerate(items)
        ]
        add_styled_textbox(
            slide,
            sx + 0.20,
            sy + 0.68,
            card_w - 0.40,
            sh_h - 0.80,
            blocks,
            style,
            lang_mode=lang_mode,
            name=f"node_pillar_body_{idx}",
        )


def render_center_hub_cards(
    slide,
    box: dict,
    style: dict,
    items: list[dict],
    hub_icon: str = "shield",
    hub_hex: str | None = None,
    card_fill: str = "#F2F6FA",
    card_line: str = "#DCE7F2",
    lang_mode: str = "zh",
) -> None:
    """
    Centered circular brand icon hub flanked by 4 soft rectangular cards with 2-tier broken
    typography (`Bold lead-in` + `Regular detail`) and ZERO pointer lines.
    """
    pal = style["palette"]
    hub_col = hub_hex or pal["brand_secondary"]
    cx = box["left"] + box["width"] / 2.0
    cy = box["top"] + box["height"] / 2.0 + 0.08

    add_rect(slide, cx - 1.20, cy - 1.20, 2.40, 2.40, fill_hex=None, line_hex="#D4E7F5", line_pt=1.5, oval=True, name="deco_hub_halo")
    add_rect(slide, cx - 1.02, cy - 1.02, 2.04, 2.04, fill_hex=hub_col, line_hex=None, oval=True, name="deco_hub_circle")
    add_icon(slide, hub_icon, cx - 0.46, cy - 0.46, 0.92, "#FFFFFF", name="deco_hub_ico")

    card_w = min(4.54, (box["width"] - 2.60) / 2.0)
    card_h = min(2.26, (box["height"] - 0.42) / 2.0)
    xs = [box["left"], box["left"] + box["width"] - card_w]
    ys = [box["top"] + 0.08, box["top"] + 0.08 + card_h + 0.36]

    for idx, it in enumerate(items[:4], 1):
        qx = xs[(idx - 1) % 2]
        qy = ys[(idx - 1) // 2]
        col = it.get("color", pal["brand_primary"])
        add_rect(slide, qx, qy, card_w, card_h, card_fill, line_hex=card_line, line_pt=0.95, radius_adj=0.03, name=f"card_bg_hub_{idx}")
        add_rect(slide, qx + 0.22, qy + 0.16, 0.42, 0.038, col, name=f"deco_hub_rule_{idx}")
        add_icon_badge(slide, it.get("icon", "layers"), qx + 0.22, qy + 0.30, 0.34, bg_hex=col, icon_hex="#FFFFFF", name_prefix=f"deco_hub_ico_{idx}")
        add_styled_textbox(
            slide,
            qx + 0.66,
            qy + 0.31,
            card_w - 0.90,
            0.32,
            [{"primary": it["title"], "role": "card_title", "size": 13.5, "color": pal["text_primary"], "bold": True}],
            style,
            lang_mode=lang_mode,
            v_anchor=MSO_ANCHOR.MIDDLE,
            name=f"node_quad_title_{idx}",
        )
        add_two_tier_spec_textbox(
            slide,
            qx + 0.22,
            qy + 0.78,
            card_w - 0.44,
            card_h - 0.94,
            it["body"],
            style,
            lead_pt=10.0,
            rest_pt=8.9,
            lead_hex=pal["text_primary"],
            rest_hex="#475569",
            v_anchor=MSO_ANCHOR.TOP,
            space_before_pt=3.5,
            name=f"node_quad_body_{idx}",
        )


def render_narrow_side_showcase(
    slide,
    style: dict,
    photo_blob_or_path: bytes | str,
    kicker: str,
    title: str,
    overview: str,
    spec_heading: str,
    spec_items: list[str],
    safety_text: str | None = None,
    side_w: float = 4.35,
    panel_hex: str | None = None,
    watermark: str | None = None,
    category_ico: str = "blocks",
    lang_mode: str = "zh",
) -> None:
    """
    Unified portrait/square product showcase: narrow ~33% left brand editorial panel
    (with tight 2-tier broken spec rows & slim safety footnote) + right soft contrast photo mat.
    """
    pal = style["palette"]
    sw = style["canvas"]["width_in"]
    sh_h = style["canvas"]["height_in"]
    mr = style["grid"]["margin_right"]
    p_hex = panel_hex or pal["brand_primary"]

    add_rect(slide, 0.0, 0.0, side_w, sh_h, p_hex, name="card_bg_equip_side")

    px, py = side_w + 0.36, 0.88
    pw, ph = sw - mr - px, sh_h - 1.26
    add_photo_contrast_mat(slide, px, py, pw, ph, name="card_bg_equip_mat")
    if watermark:
        add_styled_textbox(
            slide,
            px + pw - 1.24,
            py + 0.14,
            1.04,
            0.56,
            [{"primary": watermark, "role": "kpi_number", "size": 34, "color": "#BFDEF3", "bold": True}],
            style,
            lang_mode="en",
            align=PP_ALIGN.RIGHT,
            name="deco_watermark_num",
        )
    add_contained_picture(slide, photo_blob_or_path, px, py + 0.52, pw, ph - 0.68, pad=0.16, name="photo_equip_main")

    lx = 0.56
    lw = side_w - lx - 0.28
    add_icon_badge(slide, category_ico, lx, 1.38, 0.24, bg_hex=None, icon_hex="#FFFFFF", ring_hex="#FFFFFF", ring_pt=1.0, name_prefix="deco_s_kicker")
    add_styled_textbox(
        slide, lx + 0.32, 1.40, lw - 0.32, 0.22,
        [{"primary": kicker, "role": "section_kicker", "size": 8.6, "color": "#E0F3FE", "bold": True}],
        style, lang_mode=lang_mode, on_brand=True, name="node_spec_kicker",
    )
    add_styled_textbox(
        slide, lx, 1.70, lw, 0.44,
        [{"primary": title, "role": "slide_title", "size": 24 if len(title) > 6 else 26, "color": "#FFFFFF", "bold": True}],
        style, lang_mode=lang_mode, v_anchor=MSO_ANCHOR.TOP, on_brand=True, name="title_equip",
    )
    add_styled_textbox(
        slide, lx, 2.20, lw, 0.68,
        [{"primary": overview, "role": "body", "size": 9.1, "color": "#EEF8FE", "bold": False}],
        style, lang_mode=lang_mode, on_brand=True, name="body_equip_overview",
    )

    g2_y = 2.94
    add_rect(slide, lx, g2_y, 0.40, 0.032, "#FFFFFF", name="deco_s_sec_bar")
    add_styled_textbox(
        slide, lx, g2_y + 0.09, lw, 0.26,
        [{"primary": spec_heading, "role": "card_title", "size": 11.5, "color": "#FFFFFF", "bold": True}],
        style, lang_mode=lang_mode, on_brand=True, name="node_spec_heading",
    )

    feat_icons = ["layers", "sparkles", "check_circle"]
    row_y0 = g2_y + 0.44
    row_h, row_gap = 0.56, 0.18
    for bi, sp_txt in enumerate(spec_items):
        ry = row_y0 + bi * (row_h + row_gap)
        add_icon_badge(
            slide, feat_icons[bi % 3], lx, ry + 0.04, 0.24,
            bg_hex=None, icon_hex="#FFFFFF", ring_hex="#BAE6FD", ring_pt=1.0, name_prefix=f"deco_s_sp_{bi+1}",
        )
        add_two_tier_spec_textbox(
            slide, lx + 0.32, ry, lw - 0.32, row_h, sp_txt, style,
            lead_pt=9.6, rest_pt=8.4, lead_hex="#FFFFFF", rest_hex="#E0F2FE",
            v_anchor=MSO_ANCHOR.TOP, space_before_pt=2.5, name=f"node_spec_item_{bi+1}",
        )
        if bi < len(spec_items) - 1:
            add_rect(slide, lx, ry + row_h + row_gap * 0.42, lw, 0.008, "#6CC3EB", name=f"deco_s_div_{bi+1}")

    if safety_text:
        add_minimal_safety_footnote(slide, lx, 5.87, lw, 0.48, safety_text, style, on_brand=True, size_pt=7.7, name="node_safety_text")


def render_bottom_bar_showcase(
    slide,
    style: dict,
    photo_blob_or_path: bytes | str,
    kicker: str,
    title: str,
    overview: str,
    spec_heading: str,
    spec_items: list[str],
    safety_text: str | None = None,
    bar_h: float = 2.54,
    panel_hex: str | None = None,
    watermark: str | None = None,
    category_ico: str = "blocks",
    lang_mode: str = "zh",
) -> None:
    """
    Unified wide/panoramic showcase: top panoramic pale-blue photo mat + sleek full-width
    bottom brand band housing title/overview left and 3-col 2-tier broken specs right.
    """
    pal = style["palette"]
    sw = style["canvas"]["width_in"]
    sh_h = style["canvas"]["height_in"]
    ml = style["grid"]["margin_left"]
    mr = style["grid"]["margin_right"]
    usable_w = sw - ml - mr
    p_hex = panel_hex or pal["brand_primary"]

    bar_y = sh_h - bar_h
    sy, sh_box = 0.84, max(2.2, bar_y - 1.04)
    add_photo_contrast_mat(slide, ml, sy, usable_w, sh_box, name="card_bg_pano_mat")
    if watermark:
        add_styled_textbox(
            slide, ml + 0.24, sy + 0.14, 1.10, 0.58,
            [{"primary": watermark, "role": "kpi_number", "size": 36, "color": "#BFDEF3", "bold": True}],
            style, lang_mode="en", name="deco_watermark_num",
        )
    add_contained_picture(slide, photo_blob_or_path, ml + 0.70, sy, usable_w - 1.40, sh_box, pad=0.14, name="photo_equip_pano")

    add_rect(slide, 0.0, bar_y, sw, bar_h, p_hex, name="card_bg_equip_bottom")

    lx, lw = ml, 3.74
    add_icon_badge(slide, category_ico, lx, bar_y + 0.18, 0.24, bg_hex=None, icon_hex="#FFFFFF", ring_hex="#FFFFFF", ring_pt=1.0, name_prefix="deco_b_kicker")
    add_styled_textbox(
        slide, lx + 0.32, bar_y + 0.19, lw - 0.32, 0.22,
        [{"primary": kicker, "role": "section_kicker", "size": 8.6, "color": "#E0F3FE", "bold": True}],
        style, lang_mode=lang_mode, on_brand=True, name="node_spec_kicker",
    )
    add_styled_textbox(
        slide, lx, bar_y + 0.48, lw, 0.42,
        [{"primary": title, "role": "slide_title", "size": 22 if len(title) > 7 else 24, "color": "#FFFFFF", "bold": True}],
        style, lang_mode=lang_mode, v_anchor=MSO_ANCHOR.TOP, on_brand=True, name="title_equip",
    )
    add_styled_textbox(
        slide, lx, bar_y + 0.96, lw, 1.24,
        [{"primary": overview, "role": "body", "size": 9.2, "color": "#EEF8FE", "bold": False}],
        style, lang_mode=lang_mode, on_brand=True, name="body_equip_overview",
    )

    add_rect(slide, ml + lw + 0.20, bar_y + 0.20, 0.01, bar_h - 0.42, "#6CC3EB", name="deco_b_vdiv")

    rx = ml + lw + 0.42
    rw = sw - mr - rx
    add_rect(slide, rx, bar_y + 0.20, 0.38, 0.03, "#FFFFFF", name="deco_b_sec_bar")
    add_styled_textbox(
        slide, rx + 0.48, bar_y + 0.14, 3.00, 0.26,
        [{"primary": spec_heading, "role": "card_title", "size": 11.2, "color": "#FFFFFF", "bold": True}],
        style, lang_mode=lang_mode, on_brand=True, name="node_spec_heading",
    )

    feat_icons = ["layers", "sparkles", "check_circle"]
    n_specs = max(1, len(spec_items))
    col_gap = 0.20
    each_w = (rw - col_gap * (n_specs - 1)) / n_specs
    col_y = bar_y + 0.50
    for bi, sp_txt in enumerate(spec_items):
        cx = rx + bi * (each_w + col_gap)
        add_icon_badge(
            slide, feat_icons[bi % 3], cx, col_y + 0.03, 0.22,
            bg_hex=None, icon_hex="#FFFFFF", ring_hex="#BAE6FD", ring_pt=1.0, name_prefix=f"deco_b_sp_{bi+1}",
        )
        add_two_tier_spec_textbox(
            slide, cx + 0.28, col_y, each_w - 0.28, 1.24, sp_txt, style,
            lead_pt=9.0, rest_pt=8.2, lead_hex="#FFFFFF", rest_hex="#E0F2FE",
            v_anchor=MSO_ANCHOR.TOP, space_before_pt=2.5, name=f"node_spec_item_{bi+1}",
        )

    if safety_text:
        add_minimal_safety_footnote(slide, rx, bar_y + 1.94, rw, 0.42, safety_text, style, on_brand=True, size_pt=7.7, name="node_safety_text")

