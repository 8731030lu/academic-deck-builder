# -*- coding: utf-8 -*-
"""v2 layout planner: rule-based, explainable layout decisions.

Rules (recorded in layout_plan.json / build_log.decisions):
  R-TITLE-OK       title fits at the preferred size
  R-TITLE-SHRINK   title shrunk along the 28->24->20pt ladder (<=3 lines, fits box height)
  R-TITLE-OVERFLOW title still overflows at 20pt -> caller must flag deviation
  R-BODY-OK        body fits at the preferred size ladder
  R-BODY-SHRINK    body shrunk 2pt per step down to the floor (14/12/12pt)
  R-BODY-OVERFLOW  body still overflows at the floor -> split/trim page (never below floor)
  R-FIG-CONTAIN    aspect-preserving contain in the assigned cell
  R-FIG-COVER      aspect-preserving cover with real crop (python-pptx backend)
  R-FIG-GRID       multi-figure grid (1x2 / 2x2) with uniform gap and caption strip

CLI: python3 layout_planner.py <spec.json> <template_report.json> <out_plan.json>
"""
import sys
import os

_THIS = os.path.dirname(os.path.abspath(__file__))
if _THIS not in sys.path:
    sys.path.insert(0, _THIS)

from common import load_json, save_json  # noqa: E402
from layout_metrics import MetricsEngine  # noqa: E402

TITLE_FLOOR = 20
TITLE_STEP = 4
BODY_STEP = 2
BODY_FLOORS = [14, 12, 12]
COMPACT_BODY_FLOORS = [11, 10, 10]
TITLE_MAX_LINES = 3
# v4: keep ~8% vertical slack. The 1.20x line model is calibrated on
# PowerPoint COM; LibreOffice and font substitutions can run slightly taller,
# so fits target 92% of the box instead of 98%/100%.
FIT_RATIO = 0.92
GAP_IN = 0.15
CAPTION_H_IN = 0.32


def plan_title(engine, title, box_w_in, box_h_in, fonts, preferred=28):
    preferred = max(int(preferred), TITLE_FLOOR)
    ladder = []
    s = preferred
    while s >= TITLE_FLOOR:
        ladder.append(s)
        s -= TITLE_STEP
    if TITLE_FLOOR not in ladder:
        ladder.append(TITLE_FLOOR)
    last = None
    for i, size in enumerate(ladder):
        m = engine.measure_title(title, size, box_w_in,
                                 fonts.get("title_latin"), fonts.get("title_ea"))
        last = m
        if m["lines"] <= TITLE_MAX_LINES and m["height_in"] <= box_h_in * FIT_RATIO:
            m["fits"] = True
            m["rule"] = "R-TITLE-OK" if i == 0 else "R-TITLE-SHRINK"
            m["ladder"] = ladder
            m["box"] = [round(box_w_in, 2), round(box_h_in, 2)]
            return m
    last = dict(last or {"size": TITLE_FLOOR, "lines": 1, "height_in": 0.0})
    last["fits"] = False
    last["rule"] = "R-TITLE-OVERFLOW"
    last["ladder"] = ladder
    last["box"] = [round(box_w_in, 2), round(box_h_in, 2)]
    return last


def plan_body(engine, bullets, box_w_in, box_h_in, fonts, sizes=None, floors=None):
    sizes = list(sizes or [18, 16, 14])
    floors = list(floors or BODY_FLOORS)
    while len(floors) < len(sizes):
        floors.append(floors[-1])
    lat, ea = fonts.get("body_latin"), fonts.get("body_ea")
    m = engine.measure_block(bullets, sizes, box_w_in, lat, ea)
    shrunk_from = None
    steps = 0
    if m["height_in"] > box_h_in * FIT_RATIO:
        shrunk_from = list(sizes)
        while m["height_in"] > box_h_in * FIT_RATIO and steps < 8:
            new = [max(floors[i], s - BODY_STEP) for i, s in enumerate(sizes)]
            if new == sizes:
                break
            sizes = new
            m = engine.measure_block(bullets, sizes, box_w_in, lat, ea)
            steps += 1
    overflow = m["height_in"] > box_h_in * FIT_RATIO
    if overflow:
        rule = "R-BODY-OVERFLOW"
    elif shrunk_from:
        rule = "R-BODY-SHRINK"
    else:
        rule = "R-BODY-OK"
    return {
        "sizes": sizes,
        "est_h_in": m["height_in"],
        "paragraphs": m["paragraphs"],
        "overflow": overflow,
        "shrunk_from": shrunk_from,
        "rule": rule,
        "box": [round(box_w_in, 2), round(box_h_in, 2)],
        "fit_ratio": FIT_RATIO,
    }


def grid_cells(box, n, gap=GAP_IN, caption_h=CAPTION_H_IN):
    """Return n cell boxes (x, y, w, h) inside box, reserving a caption strip."""
    x, y, w, h = box
    if n <= 1:
        return [(round(x, 2), round(y, 2), round(w, 2), round(max(0.4, h - caption_h), 2))]
    if n == 2:
        rows, cols = (2, 1) if (w / max(h, 0.1)) < 1.35 else (1, 2)
    elif n == 3:
        rows, cols = 2, 2
    else:
        rows, cols = 2, 2
    cw = (w - gap * (cols - 1)) / cols
    ch = (h - gap * (rows - 1)) / rows
    cells = []
    for r in range(rows):
        for c in range(cols):
            if len(cells) >= n:
                break
            cx = x + c * (cw + gap)
            cy = y + r * (ch + gap)
            cells.append((round(cx, 2), round(cy, 2), round(cw, 2), round(max(0.4, ch - caption_h), 2)))
    return cells


def plan_deck(spec, template_report=None, engine=None):
    engine = engine or MetricsEngine()
    meta = spec.get("meta", {}) or {}
    tf = (template_report or {}).get("theme_fonts", {}) or {}
    fonts = {
        "title_latin": meta.get("font_title_latin") or tf.get("major_latin") or "Calibri",
        "title_ea": meta.get("font_title_ea") or tf.get("major_ea") or "Microsoft YaHei",
        "body_latin": meta.get("font_latin") or tf.get("minor_latin") or "Calibri",
        "body_ea": meta.get("font_ea") or tf.get("minor_ea") or "Microsoft YaHei",
    }
    w_in = float((meta.get("slide_size_in") or [13.333, 7.5])[0])
    h_in = float((meta.get("slide_size_in") or [13.333, 7.5])[1])
    preferred = int(meta.get("title_size", 28))
    body_sizes = list(meta.get("body_sizes", [18, 16, 14]))
    slides = []
    for s in spec.get("slides", []):
        role = s.get("role", "content")
        figs = s.get("figures") or ([s["figure"]] if s.get("figure") else [])
        has_fig = bool(figs)
        tw, th = (w_in - 1.0, 1.0)
        bw, bh = (w_in - 1.1, h_in - 2.25)
        if has_fig and role in ("content", "two_col", "figure") and (figs[0].get("side", "right") == "right"):
            bw = min(bw, 0.52 * w_in - 0.75)
        rec = {"id": s.get("id"), "role": role}
        if s.get("title"):
            rec["title"] = plan_title(engine, s["title"], tw, th, fonts, preferred)
        if s.get("bullets"):
            rec["body"] = plan_body(engine, s["bullets"], bw, bh, fonts,
                                    s.get("body_sizes") or body_sizes, BODY_FLOORS)
        if has_fig:
            region = "right" if (figs[0].get("side", "right") == "right" and role != "figure") else "full"
            if role == "figure":
                bx = (0.7, 1.55, w_in - 1.4, h_in - 2.65)
            elif region == "right":
                bx = (0.56 * w_in, 1.5, 0.44 * w_in - 0.45, h_in - 2.3)
            else:
                bx = (0.7, h_in - 2.55, w_in - 1.4, 1.85)
            cells = grid_cells(bx, len(figs))
            rec["figures"] = {
                "count": len(figs),
                "region": region,
                "cells": cells,
                "rules": ["R-FIG-GRID"] if len(figs) > 1 else [
                    "R-FIG-COVER" if figs[0].get("fit") == "cover" else "R-FIG-CONTAIN"],
            }
        slides.append(rec)
    return {"schema_version": "2.0", "fonts": fonts, "slide_size_in": [w_in, h_in],
            "slides": slides, "engine": engine.info()}


if __name__ == "__main__":
    if len(sys.argv) < 4:
        print("usage: python3 layout_planner.py <spec.json> <template_report.json> <out_plan.json>")
        sys.exit(2)
    spec = load_json(sys.argv[1], {})
    trep = load_json(sys.argv[2], None)
    plan = plan_deck(spec, trep)
    out = save_json(sys.argv[3], plan)
    print("LAYOUT_PLAN_OK", out)
    for s in plan["slides"]:
        t = s.get("title") or {}
        b = s.get("body") or {}
        print("  slide %s title=%spt/%sL/%s body=%s/%sH" % (
            s["id"], t.get("size"), t.get("lines"), t.get("rule"),
            (b.get("sizes") or [None])[0], b.get("rule")))
    sys.exit(0)
