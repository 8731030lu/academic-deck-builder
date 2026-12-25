# -*- coding: utf-8 -*-
"""Phase 6 (v2): build the template-conformant deck from deck_spec.json.

Usage:
  python3 04_deck_build.py <deck_spec.json> <template.pptx> <out.pptx> <WORKDIR>

v2 changes (see CHANGE_LOG.md):
  - text fit uses REAL font metrics via layout_metrics.py (G1),
  - titles use a 28->24->20pt ladder / up to 3 lines with box-height check (G2),
  - cover fit uses real crop in pptxlib (G3),
  - fonts are resolved against installed font files and env_report; missing
    fonts or non-CJK east-asian fonts are substituted and recorded (G4),
  - multi-figure grids (1x2 / 2x2) with uniform gap + caption strip,
  - per-slide body_sizes / title_size overrides (used by 08_repair_loop.py),
  - build_log schema 2.0 with rule ids and font substitutions.
"""
import os
import re
import sys

_THIS = os.path.dirname(os.path.abspath(__file__))
if _THIS not in sys.path:
    sys.path.insert(0, _THIS)

import layout_metrics  # noqa: E402
import layout_planner  # noqa: E402
import pptxlib  # noqa: E402
from common import (load_json, save_json, read_theme_and_bg, rgb_to_hex,  # noqa: E402
                    rel_luminance, contrast_ratio, hex_to_rgb, restore_template_backgrounds)

SPEC_PATH = sys.argv[1]
TEMPLATE = sys.argv[2] if len(sys.argv) > 2 else ""
OUT_PPTX = sys.argv[3] if len(sys.argv) > 3 else os.path.join("/app/output", "deck.pptx")
WORKDIR = sys.argv[4] if len(sys.argv) > 4 else "/app/work"
os.environ.setdefault("WORK_DIR", WORKDIR)

spec = load_json(SPEC_PATH, {})
meta = spec.get("meta", {}) or {}
slides_spec = spec.get("slides", []) or []
if not slides_spec:
    print("DECK_BUILD_FAIL empty spec")
    sys.exit(2)

# ---- open template / fallback --------------------------------------------
deck = None
open_error = None
if TEMPLATE and os.path.exists(TEMPLATE):
    try:
        deck = pptxlib.open_template(TEMPLATE)
    except Exception as e:
        open_error = repr(e)
    if deck is None:
        open_error = "cannot parse template (backend=%s)" % pptxlib.ensure_pptx()
else:
    open_error = "template missing" if TEMPLATE else "no template path given"

if deck is None:
    w_in = float((meta.get("slide_size_in") or [13.333, 7.5])[0])
    h_in = float((meta.get("slide_size_in") or [13.333, 7.5])[1])
    deck = pptxlib.new_fallback(w_in, h_in)

try:
    removed = deck.clear_slides()
except Exception as e:
    removed = None
    open_error = open_error or ("clear_slides_failed:%r" % (e,))

tpl_report = load_json(os.path.join(WORKDIR, "template_report.json"), {}) if TEMPLATE else {}
theme_fonts = tpl_report.get("theme_fonts") or deck.theme_fonts or {}
theme_colors = tpl_report.get("theme_colors") or deck.colors or {}
env_report = load_json(os.path.join(WORKDIR, "env_report.json"), {}) or {}

# ---- metrics engine + font resolution (G1/G4) ------------------------------
engine = layout_metrics.MetricsEngine(workdir=WORKDIR, env_report=env_report)


def resolve_fonts(meta, theme_fonts, engine):
    subs = []

    def pick(requested, kind, default_family):
        req = requested or default_family
        info = engine.resolve_family(req, kind)
        if kind == "ea":
            if not info.get("path"):
                fb = engine.resolve_family("", "ea")
                used = fb.get("resolved") or default_family
                subs.append({"requested": req, "used": used, "kind": kind, "reason": "font_missing"})
                return used
            if not info.get("exact"):
                used = info.get("resolved") or default_family
                subs.append({"requested": req, "used": used, "kind": kind, "reason": "font_missing"})
                return used
            if not info.get("cjk_ok"):
                fb = engine.resolve_family("", "ea")
                used = fb.get("resolved") or default_family
                subs.append({"requested": req, "used": used, "kind": kind, "reason": "no_cjk_coverage"})
                return used
            return req
        # latin
        if info.get("path") is None or not info.get("exact"):
            if info.get("path"):
                used = info.get("resolved") or default_family
            else:
                used = (engine.resolve_family("", "latin").get("resolved") or default_family)
            subs.append({"requested": req, "used": used, "kind": kind, "reason": "font_not_installed"})
            return used
        return req

    fonts = {
        "title_latin": pick(meta.get("font_title_latin") or theme_fonts.get("major_latin"), "latin", "Calibri"),
        "title_ea": pick(meta.get("font_title_ea") or theme_fonts.get("major_ea"), "ea", "Noto Sans CJK SC"),
        "body_latin": pick(meta.get("font_latin") or theme_fonts.get("minor_latin"), "latin", "Calibri"),
        "body_ea": pick(meta.get("font_ea") or theme_fonts.get("minor_ea"), "ea", "Noto Sans CJK SC"),
    }
    return fonts, subs


env_fonts = env_report.get("fonts", {}) if isinstance(env_report, dict) else {}
FONTS, FONT_SUBS = resolve_fonts(meta, theme_fonts, engine)
if FONTS["title_ea"] in (None, ""):
    FONTS["title_ea"] = FONTS["body_ea"]
if FONTS["body_latin"] in (None, ""):
    FONTS["body_latin"] = "Calibri"

COLORS = {}


def _hex_ok(c):
    return bool(re.fullmatch(r"[0-9A-Fa-f]{6}", c or ""))


# ---- template-aware colors (v3): follow master background + theme dk1/lt1 --
tpl_bg_info = read_theme_and_bg(TEMPLATE) if (TEMPLATE and os.path.exists(TEMPLATE)) else {
    "scheme": {}, "background_rgb": (255, 255, 255), "background_hex": "FFFFFF",
    "background_source": "default"}
scheme = dict(theme_colors or {})
for _k, _v in (tpl_bg_info.get("scheme") or {}).items():
    scheme.setdefault(_k, _v)
BG_RGB = tpl_bg_info.get("background_rgb") or (255, 255, 255)


def make_colors(bg_info):
    """Theme-aware colors for a given background (solid/gradient/image)."""
    bg_rgb = (bg_info or {}).get("rgb") or (bg_info or {}).get("background_rgb") or (255, 255, 255)
    samples = (bg_info or {}).get("sample_rgbs") or [bg_rgb]
    dark = rel_luminance(bg_rgb) < 0.40
    cand = [scheme.get("lt1") if dark else scheme.get("dk1")]
    cand += ["FFFFFF" if dark else "1F1F1F", "1F1F1F" if dark else "FFFFFF"]
    valid = []
    for c in cand:
        if _hex_ok(c) and c.upper() not in valid:
            valid.append(c.upper())
    if not valid:
        valid = ["FFFFFF" if dark else "1F1F1F"]
    best = valid[0]
    best_min = -1.0
    for c in valid:
        try:
            rgb = hex_to_rgb(c)
            mn = min(contrast_ratio(rgb, s) for s in samples)
        except Exception:
            mn = 0.0
        if mn > best_min:
            best_min, best = mn, c
    text = best
    muted = "D9D9D9" if dark else "595959"
    sub = "E7E6E6" if dark else "404040"
    accent = scheme.get("accent1") if _hex_ok(scheme.get("accent1")) else "4472C4"
    cols = {
        "dk1": text, "title": text, "body": text, "subtitle": sub,
        "footer": muted, "caption": muted, "accent": accent,
        "background": rgb_to_hex(bg_rgb),
    }
    for k in ("dk1", "title", "body", "subtitle", "footer", "caption", "accent", "background"):
        if not _hex_ok(cols.get(k)):
            cols[k] = {"background": "FFFFFF", "accent": "4472C4"}.get(k, "1F1F1F")
    return cols


BASE_COLORS = make_colors(tpl_bg_info)
COLORS = dict(BASE_COLORS)
_DARK = rel_luminance(BG_RGB) < 0.40

SIZES = {
    "title": int(meta.get("title_size", 28)),
    "body": list(meta.get("body_sizes", [18, 16, 14])),
}
FLOORS = {"title": layout_planner.TITLE_FLOOR, "body": list(layout_planner.BODY_FLOORS),
          "body_compact": list(layout_planner.COMPACT_BODY_FLOORS)}

FOOTER_ON = meta.get("footer_on", True)
PAGE_NUM_ON = meta.get("page_num_on", True)

# ---- layout picking --------------------------------------------------------
ROLE_PATTERNS = {
    "title": ["title slide", "标题幻灯片", "title"],
    "agenda": ["agenda", "目录", "contents", "提纲"],
    "section": ["section", "节标题", "divider", "section header"],
    "content": ["title and content", "标题和内容", "title and text", "标题和文本"],
    "two_col": ["two content", "两栏内容", "comparison", "比较", "two text"],
    "figure": ["picture with caption", "图片与标题", "title only", "仅标题", "picture"],
    "closing": ["closing", "结束", "thank", "致谢", "quote"],
    "blank": ["blank", "空白"],
}


def layout_score(lay, role):
    kinds = {p.get("type") for p in lay.get("placeholders", [])}
    score = 0
    if role in ("content", "agenda", "closing", "two_col") and "title" in kinds and "body" in kinds:
        score = 3
    elif role == "section" and "title" in kinds:
        score = 3
    elif role == "figure" and "picture" in kinds:
        score = 3
    elif role == "two_col" and "picture" in kinds and "body" in kinds:
        score = 2
    elif "title" in kinds and "body" in kinds:
        score = 2
    elif "title" in kinds:
        score = 1
    if any(p.get("vert") for p in lay.get("placeholders", [])):
        score -= 2
    return score


def pick_layout(layouts, role, explicit):
    if explicit:
        for lay in layouts:
            if explicit.lower() in (lay.get("name") or "").lower():
                return lay, "explicit"
    for pat in ROLE_PATTERNS.get(role, []):
        for lay in layouts:
            if pat in (lay.get("name") or "").lower():
                if role in ("content", "agenda", "closing") and any(
                    p.get("vert") for p in lay.get("placeholders", [])
                ):
                    continue
                return lay, "pattern:%s" % pat
    best = None
    best_score = -1
    for lay in layouts:
        sc = layout_score(lay, role)
        if sc > best_score:
            best, best_score = lay, sc
    if best is not None:
        return best, "scored:%d" % best_score
    if layouts:
        return layouts[0], "first"
    return None, "none"


def layout_ph_rect(lay, kind):
    for p in (lay or {}).get("placeholders", []):
        if p.get("type") == kind and p.get("x") is not None:
            return (p["x"], p["y"], p["w"], p["h"])
    return None


def region_for(deck, figs, role, lay):
    w, h = deck.w_in, deck.h_in
    ph_rect = layout_ph_rect(lay, "picture")
    side = (figs[0].get("side", "right") if figs else "right")
    if role == "figure" and ph_rect:
        return "picture_ph", ph_rect
    if role == "figure":
        return "full", (0.7, 1.55, w - 1.4, h - 2.65)
    if side == "bottom":
        return "bottom", (0.7, h - 2.55, w - 1.4, 1.85)
    if role == "two_col" or side == "right":
        return "right", (0.56 * w, 1.5, 0.44 * w - 0.45, h - 2.3)
    if side == "left":
        return "left", (0.5, 1.5, 0.42 * w, h - 2.3)
    return "full", (0.7, 1.55, w - 1.4, h - 2.65)


# ---- main loop --------------------------------------------------------------
log = {
    "schema_version": "2.0",
    "template": TEMPLATE or None,
    "template_parse_error": open_error,
    "template_sample_slides_removed": removed,
    "backend": deck.backend,
    "inheritance": deck.inheritance,
    "slide_size_in": [deck.w_in, deck.h_in],
    "fonts": FONTS,
    "font_substitutions": FONT_SUBS,
    "metrics_engine": engine.info(),
    "colors": BASE_COLORS,
    "background": {"hex": BASE_COLORS["background"], "source": tpl_bg_info.get("background_source"),
                   "kind": tpl_bg_info.get("background_kind"),
                   "stops": tpl_bg_info.get("stops"),
                   "sample_rgbs": [rgb_to_hex(c) for c in (tpl_bg_info.get("sample_rgbs") or [])],
                   "layout_backgrounds": {k: v.get("hex") for k, v in (tpl_bg_info.get("layouts") or {}).items()
                                          if v.get("source") != tpl_bg_info.get("background_source")},
                   "dark_follow_lt1": bool(_DARK)},
    "sizes": SIZES,
    "floors": FLOORS,
    "slides": [],
    "warnings": [],
}
spec_resolved = {"meta": dict(meta), "slides": []}

for idx, ss in enumerate(slides_spec):
    sid = ss.get("id", idx + 1)
    role = ss.get("role", "content")
    title = (ss.get("title") or "").strip()
    bullets = ss.get("bullets") or []
    figs = []
    if ss.get("figures"):
        figs = [f for f in ss["figures"] if isinstance(f, dict)]
    elif ss.get("figure"):
        figs = [ss["figure"]]
    note = ss.get("note") or ""
    lay, reason = pick_layout(deck.layouts, role, ss.get("layout"))
    lay_idx = lay["idx"] if lay else 0
    slide = deck.add_slide(lay_idx)
    lay_name = lay["name"] if lay else None
    lay_bg = (tpl_bg_info.get("layouts") or {}).get(lay_name) if lay_name else None
    if lay_bg and (rgb_to_hex(lay_bg.get("rgb") or (255, 255, 255)) or "FFFFFF") != BASE_COLORS["background"]:
        COLORS = make_colors(lay_bg)
        _sbg = {"hex": COLORS["background"], "source": lay_bg.get("source"),
                "kind": lay_bg.get("kind"), "layout_override": True}
    else:
        COLORS = dict(BASE_COLORS)
        _sbg = {"hex": COLORS["background"], "source": tpl_bg_info.get("background_source"),
                "kind": tpl_bg_info.get("background_kind"), "layout_override": False}
    rec = {
        "id": sid, "role": role,
        "layout": {"idx": lay_idx, "name": lay["name"] if lay else None},
        "layout_reason": reason,
        "master": slide.master_name(),
        "background": _sbg,
        "colors": dict(COLORS),
        "deviations": [],
        "decisions": {},
        "fit": {},
        "figure": None,
        "figures": [],
    }
    if open_error:
        rec["deviations"].append("template_unavailable:%s" % open_error)

    # ---- title (G2: ladder + wrap with box-height check) -----------------
    if title:
        trect = layout_ph_rect(lay, "title") or (0.5, 0.3, deck.w_in - 1.0, 1.0)
        tplan = layout_planner.plan_title(engine, title, trect[2], trect[3], FONTS,
                                          int(ss.get("title_size") or SIZES["title"]))
        title_size = tplan["size"]
        rec["title_fit"] = tplan
        rec["decisions"]["title"] = tplan["rule"]
        if not tplan["fits"]:
            rec["deviations"].append("title_overflow_unresolved:size=%d lines=%d" % (title_size, tplan["lines"]))
        elif title_size != int(ss.get("title_size") or SIZES["title"]):
            rec["deviations"].append("title_shrunk:%d->%d" % (int(ss.get("title_size") or SIZES["title"]), title_size))
        sh = slide.set_title(title, size_pt=title_size, bold=True, color=COLORS["title"],
                             latin=FONTS["title_latin"], ea=FONTS["title_ea"])
        rec["title_ph_used"] = sh is not None
        if sh is None:
            rec["deviations"].append("title_placeholder_missing")
            slide.add_textbox(0.5, 0.32, deck.w_in - 1.0, 1.0,
                              [{"text": title, "bold": True}], title_size, COLORS["title"],
                              FONTS["title_latin"], FONTS["title_ea"], name="Title")
    else:
        rec["title_ph_used"] = False

    # ---- subtitle / meta line (cover) ------------------------------------
    sh2 = None
    sub = ""
    if role == "title":
        sub = ss.get("subtitle") or ""
        if sub:
            sh2 = slide.set_subtitle(sub, size_pt=18, color=COLORS["subtitle"],
                                     latin=FONTS["body_latin"], ea=FONTS["body_ea"])
            if sh2 is None:
                slide.add_textbox(0.5, 1.55, deck.w_in - 1.0, 0.6,
                                  [{"text": sub, "bullet": False}], 18, COLORS["subtitle"],
                                  FONTS["body_latin"], FONTS["body_ea"], name="Subtitle")
        if meta.get("author") or meta.get("date"):
            line = "  ·  ".join(x for x in [meta.get("author"), meta.get("date")] if x)
            slide.add_textbox(0.5, deck.h_in - 0.85, deck.w_in - 1.0, 0.4,
                              [{"text": line, "bullet": False}], 14, COLORS["footer"],
                              FONTS["body_latin"], FONTS["body_ea"], name="AuthorLine")

    # ---- table region + body (G1: real font metrics) ----------------------
    table_spec = ss.get("table") if isinstance(ss.get("table"), dict) else None
    content_top, content_bottom = 1.45, deck.h_in - 0.95
    table_region = None
    if table_spec is not None and role not in ("title", "blank"):
        if figs:
            rec["deviations"].append("table_skipped_with_figures")
            table_spec = None
        elif bullets:
            th_room = min(3.0, max(1.4, (content_bottom - content_top) * 0.50))
            table_region = (0.55, content_bottom - th_room, deck.w_in - 1.1, th_room)
        else:
            th_room = min(4.6, max(1.8, content_bottom - content_top))
            table_region = (0.55, content_top, deck.w_in - 1.1, th_room)
    if bullets and role not in ("title", "blank"):
        sizes_in = list(ss.get("body_sizes") or SIZES["body"])
        sh = slide.set_body(bullets, sizes=sizes_in, color=COLORS["body"],
                            latin=FONTS["body_latin"], ea=FONTS["body_ea"])
        rec["body_ph_used"] = sh is not None
        bx, by, bw, bh = 0.55, 1.5, deck.w_in - 1.1, deck.h_in - 2.25
        if sh is not None:
            try:
                bx, by = sh.left / 914400.0, sh.top / 914400.0
                bw, bh = sh.width / 914400.0, sh.height / 914400.0
            except Exception:
                pass
        else:
            rec["deviations"].append("body_placeholder_missing")
        if figs and figs[0].get("side", "right") == "right" and role in ("content", "two_col", "figure"):
            target_w = min(bw, 0.52 * deck.w_in - 0.75)
            if target_w < bw - 0.01:
                bw = target_w
                if sh is not None and slide.resize_ph("body", w_in=bw) is not None:
                    rec["deviations"].append("body_ph_resized_to_%.2fin_for_figure" % bw)
        if table_region is not None:
            # reserve the lower band for a native table, keeping the body above it
            new_bh = max(1.0, table_region[1] - by - 0.15)
            bh = min(bh, new_bh)
            if sh is not None:
                try:
                    slide.resize_ph("body", h_in=bh)
                except Exception:
                    pass
        sl_floors = FLOORS["body_compact"] if ss.get("compact") else FLOORS["body"]
        bplan = layout_planner.plan_body(engine, bullets, bw, bh, FONTS, sizes_in, sl_floors)
        body_sizes = bplan["sizes"]
        rec["decisions"]["body"] = bplan["rule"]
        if bplan.get("shrunk_from"):
            rec["deviations"].append("size_shrunk:%s->%s" % (bplan["shrunk_from"], body_sizes))
            if sh is not None:
                sh = slide.set_body(bullets, sizes=body_sizes, color=COLORS["body"],
                                    latin=FONTS["body_latin"], ea=FONTS["body_ea"])
        if bplan["overflow"]:
            rec["deviations"].append("overflow_remains:est=%.2fin>box=%.2fin" % (bplan["est_h_in"], bh))
        rec["fit"] = {
            "box_h_in": round(bh, 2), "box_w_in": round(bw, 2),
            "box_xywh_in": [round(bx, 2), round(by, 2), round(bw, 2), round(bh, 2)],
            "est_h_in": bplan["est_h_in"], "overflow": bplan["overflow"],
            "sizes": body_sizes, "shrunk_from": bplan.get("shrunk_from"),
            "rule": bplan["rule"], "paragraphs": bplan["paragraphs"],
            "compact": bool(ss.get("compact")), "fit_ratio": bplan.get("fit_ratio"),
        }
        if table_region is not None:
            table_region = (table_region[0], round(by + bh + 0.15, 3),
                            table_region[2], max(1.2, round(content_bottom - (by + bh + 0.15), 3)))
        if sh is None:
            paras = [{"text": b.get("text", ""), "level": b.get("level", 0), "bold": b.get("bold", False)}
                     for b in bullets]
            slide.add_textbox(bx, by, bw, bh, paras, body_sizes[0], COLORS["body"],
                              FONTS["body_latin"], FONTS["body_ea"], name="Body")
    else:
        rec["body_ph_used"] = None

    # ---- native table (v4; v5 multi-row headers + merges + fit) ------------
    if table_spec is not None and table_region is not None:
        raw_h = table_spec.get("headers") or []
        if raw_h and isinstance(raw_h[0], (list, tuple)):
            hrows = [[str(c) for c in r] for r in raw_h]
        elif raw_h:
            hrows = [[str(c) for c in raw_h]]
        else:
            hrows = []
        rows = [[str(c) for c in r] for r in (table_spec.get("rows") or []) if isinstance(r, list)]
        all_rows = hrows + rows
        tx, ty, tw, th = table_region
        ncols = max([len(r) for r in all_rows] + [1])
        nrows = len(all_rows)
        raw_cw = table_spec.get("col_widths")
        if isinstance(raw_cw, (list, tuple)) and len(raw_cw) == ncols:
            _tot = sum(max(0.01, float(v)) for v in raw_cw) or 1.0
            col_w_in = [tw * max(0.01, float(v)) / _tot for v in raw_cw]
        else:
            col_w_in = [tw / float(ncols)] * ncols
        base_size = max(8, min(16, int(table_spec.get("font_size") or 13)))
        size_pt = base_size
        est_h = 0.0
        for _sz in range(base_size, 7, -1):
            total_h = 0.0
            for ri, rowv in enumerate(all_rows):
                row_lines = 1
                for ci in range(ncols):
                    txt = rowv[ci] if ci < len(rowv) else ""
                    cpl = max(2, int(col_w_in[ci] * 72.0 / max(1.0, _sz * 0.58)))
                    row_lines = max(row_lines, -(-max(1, len(txt)) // cpl))
                total_h += max(0.24, row_lines * _sz * 1.20 / 72.0 + 0.08)
            est_h = total_h
            size_pt = _sz
            if total_h <= th * 0.97:
                break
        try:
            slide.add_table(hrows if len(hrows) > 1 else (hrows[0] if hrows else []), rows,
                            tx, ty, tw, th, size_pt=size_pt, font_size=size_pt,
                            color=COLORS["body"], accent=COLORS["accent"], bg=COLORS["background"],
                            latin=FONTS["body_latin"], ea=FONTS["body_ea"],
                            col_widths=table_spec.get("col_widths"),
                            merges=table_spec.get("merges"), align=table_spec.get("align"))
            rec["table"] = {"rows": len(rows), "header_rows": len(hrows), "cols": ncols,
                            "headers": hrows, "size_pt": size_pt,
                            "merges": len(table_spec.get("merges") or []),
                            "est_h_in": round(est_h, 2), "src": table_spec.get("src"),
                            "region_in": [round(tx, 2), round(ty, 2), round(tw, 2), round(th, 2)],
                            "native": deck.backend != "pptx_min"}
            if est_h > th * 1.02:
                rec["deviations"].append("table_may_overflow:est=%.2fin>box=%.2fin" % (est_h, th))
            rec["decisions"]["table"] = "native" if deck.backend != "pptx_min" else "text_fallback"
            if deck.backend == "pptx_min":
                rec["deviations"].append("table_simplified_to_text")
        except Exception as exc:
            rec["deviations"].append("table_build_failed:%s" % str(exc)[:80])
            rec["decisions"]["table"] = "failed"

    # ---- figures: single or multi grid (G3: cover crop) -------------------
    used_pic_ph = False
    if figs:
        mode, region = region_for(deck, figs, role, lay)
        n = len(figs)
        if mode == "picture_ph" and n == 1:
            cells = [(region[0], region[1], region[2], region[3])]
            cap_positions = [(region[0], min(region[1] + region[3] + 0.02, deck.h_in - 0.5), region[2], 0.32)]
        else:
            cells = layout_planner.grid_cells(region, n)
            cap_positions = [(c[0], c[1] + c[3] + 0.02, c[2], 0.30) for c in cells]
        if n > 1:
            rec["decisions"]["figures"] = "R-FIG-GRID"
        else:
            rec["decisions"]["figures"] = "R-FIG-COVER" if figs[0].get("fit") == "cover" else "R-FIG-CONTAIN"
        if mode == "picture_ph" and n == 1:
            # The picture is inserted as a regular picture shape inside the
            # picture-placeholder rectangle; the empty placeholder itself must
            # still be removed (v5 fix: previously it was left behind and
            # triggered no_empty_placeholders lint failure).
            rec["picture_ph_used"] = False
            rec["decisions"]["picture_placeholder"] = "replaced_with_picture_shape"
            used_pic_ph = False
        else:
            rec["deviations"].append("picture_placeholder_missing")
        for i, fig in enumerate(figs):
            cell = cells[i]
            cx, cy, cw, ch = cell
            fig_path = fig.get("file")
            entry = {"ref": fig.get("ref", ""), "file": os.path.basename(fig_path) if fig_path else None,
                     "src": fig.get("src", ""), "caption": fig.get("caption", ""),
                     "cell": [round(cx, 2), round(cy, 2), round(cw, 2), round(ch, 2)]}
            if fig_path and os.path.exists(fig_path):
                fit = fig.get("fit", "contain")
                res = slide.add_picture(fig_path, cx, cy, cw, ch, fit=fit)
                entry["placed"] = res
                if res.get("cover_unsupported"):
                    rec["deviations"].append("cover_not_supported_fallback_contain")
                cap = fig.get("caption")
                if cap:
                    cpx, cpy, cpw, cph = cap_positions[i]
                    slide.add_textbox(cpx, cpy, cpw, cph,
                                      [{"text": cap, "bullet": False}], 11, COLORS["caption"],
                                      FONTS["body_latin"], FONTS["body_ea"], name="FigCaption")
            else:
                rec["deviations"].append("figure_missing:%s" % os.path.basename(fig_path or "?"))
                slide.add_textbox(cx, cy, cw, ch,
                                  [{"text": "[图缺失: %s - %s]" % (fig.get("ref", "?"), fig.get("src", "?")),
                                    "bullet": False}], 14, COLORS["caption"],
                                  FONTS["body_latin"], FONTS["body_ea"], name="FigMissing")
                entry["status"] = "missing"
            rec["figures"].append(entry)
        rec["figure"] = rec["figures"][0] if rec["figures"] else None
        rec["figure_region"] = mode

    # ---- remove unused placeholders (kill prompt text) ---------------------
    slide.remove_phs("body", keep=sh if rec.get("body_ph_used") else None)
    if not used_pic_ph:
        slide.remove_phs("picture")
    slide.remove_phs("date")
    if role == "title":
        slide.remove_phs("subtitle", keep=sh2 if sub else None)

    # ---- footer + page number (template placeholders first) -----------------
    if FOOTER_ON and role not in ("title",):
        srcs = [b.get("src") for b in bullets if b.get("src")]
        for f in figs:
            if f.get("src"):
                srcs.append(f["src"])
        if ss.get("title_src"):
            srcs.append(ss["title_src"])
        footer = ss.get("footer") or ("来源: " + "; ".join(dict.fromkeys(srcs)) if srcs else "")
        if footer:
            fph = slide.set_footer(footer)
            if fph is None:
                slide.add_textbox(0.5, deck.h_in - 0.45, deck.w_in * 0.62, 0.35,
                                  [{"text": footer, "bullet": False}], 9, COLORS["footer"],
                                  FONTS["body_latin"], FONTS["body_ea"], name="SourceFooter")
            rec["footer"] = footer
    if PAGE_NUM_ON and role not in ("title",):
        sph = slide.set_page_number(str(sid))
        if sph is None:
            slide.add_textbox(deck.w_in - 1.0, deck.h_in - 0.45, 0.6, 0.35,
                              [{"text": str(sid), "bullet": False, "align": "r"}], 9, COLORS["footer"],
                              FONTS["body_latin"], FONTS["body_ea"], name="PageNum", align="r", bullet=False)

    # ---- notes -----------------------------------------------------------------
    note_full = (title + "\n\n" if title else "") + (note or "")
    ok = slide.set_notes(note_full)
    rec["notes_len"] = len(note_full)
    rec["notes_ok"] = bool(ok)

    log["slides"].append(rec)
    spec_resolved["slides"].append({
        "id": sid, "role": role, "layout": rec["layout"]["name"],
        "title": title, "figure": rec["figure"], "figures": rec["figures"],
        "deviations": rec["deviations"],
    })

# ---- save + verify ------------------------------------------------------------
deck.save(OUT_PPTX)
if deck.backend == "python-pptx" and TEMPLATE and os.path.exists(TEMPLATE):
    try:
        restore_template_backgrounds(TEMPLATE, OUT_PPTX)
    except Exception:
        pass
if hasattr(pptxlib, "normalize_zip"):
    try:
        pptxlib.normalize_zip(OUT_PPTX)
    except Exception:
        pass
log["out_pptx"] = OUT_PPTX
log["slide_count"] = len(log["slides"])
save_json(os.path.join(WORKDIR, "build_log.json"), log)
save_json(os.path.join(WORKDIR, "spec_resolved.json"), spec_resolved)

n_dev = sum(len(s["deviations"]) for s in log["slides"])
n_overflow = sum(1 for s in log["slides"] if s["fit"].get("overflow"))
print("DECK_BUILD_OK %s" % OUT_PPTX)
print("  slides=%d backend=%s inheritance=%s deviations=%d overflows=%d font_subs=%d" % (
    log["slide_count"], deck.backend, deck.inheritance, n_dev, n_overflow, len(FONT_SUBS)))
for sub in FONT_SUBS:
    print("  FONT_SUB: %s -> %s (%s, %s)" % (sub["requested"], sub["used"], sub["kind"], sub["reason"]))
if open_error:
    print("  WARN template not applied: %s" % open_error)
if n_overflow:
    print("  WARN overflow pages: run 08_repair_loop.py (split) or trim bullets")
sys.exit(0)
