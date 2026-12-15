# -*- coding: utf-8 -*-
"""Phase 6: build the template-conformant deck from deck_spec.json.

Usage:
  python3 04_deck_build.py <deck_spec.json> <template.pptx> <out.pptx> <WORKDIR>
  (template.pptx may be "" or missing -> pptx_min fallback, recorded honestly)

Reads WORKDIR/template_report.json (optional) for theme fonts/colors.
Writes WORKDIR/build_log.json + WORKDIR/spec_resolved.json.

Guarantees (checked by the verifier):
  - slides are added via real template layouts (slide->layout->master),
  - theme fonts/colors are preserved (latin+ea runs on every text run),
  - images are contain/cover-scaled only (aspect ratio never altered),
  - text-fit ladder with hard floors (title>=20pt, body>=12pt); overflow is
    flagged in the log instead of silently shrinking below the floor,
  - every deviation (missing placeholder/layout/font/figure) is recorded.
"""
import json
import math
import os
import sys

_THIS = os.path.dirname(os.path.abspath(__file__))
if _THIS not in sys.path:
    sys.path.insert(0, _THIS)

import pptxlib  # noqa: E402
from common import cjk_ratio, load_json, save_json  # noqa: E402

SPEC_PATH = sys.argv[1]
TEMPLATE = sys.argv[2] if len(sys.argv) > 2 else ""
OUT_PPTX = sys.argv[3] if len(sys.argv) > 3 else os.path.join("/app/output", "deck.pptx")
WORKDIR = sys.argv[4] if len(sys.argv) > 4 else "/app/work"
os.environ.setdefault("WORK_DIR", WORKDIR)

spec = load_json(SPEC_PATH, {})
meta = spec.get("meta", {})
slides_spec = spec.get("slides", []) or []
if not slides_spec:
    print("DECK_BUILD_FAIL empty spec")
    sys.exit(2)

# ---- font resolution ------------------------------------------------------
def is_cjk(ch):
    return "\u2e80" <= ch <= "\u9fff" or "\uf900" <= ch <= "\ufaff" or "\uff00" <= ch <= "\uffef"


def text_width_em(text):
    s = 0.0
    for ch in text:
        if is_cjk(ch):
            s += 1.0
        elif ch.isdigit():
            s += 0.55
        elif ch in " .,;:!?()[]{}<>-—_–\"'|/\\":
            s += 0.30
        else:
            s += 0.52
    return s


def est_block_h_in(paragraphs, sizes, box_w_in):
    total_pt = 0.0
    for p in paragraphs:
        lvl = max(0, min(int(p.get("level", 0)), len(sizes) - 1))
        size = sizes[lvl]
        em = text_width_em(p.get("text", "")) * (1.05 if p.get("bold") else 1.0)
        cpl = max(2.0, (box_w_in * 72.0) / size)
        lines = max(1, int(math.ceil(em / cpl)))
        total_pt += lines * size * 1.28 + 6.0
    return total_pt / 72.0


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

# remove template sample slides so the deck starts clean at our slide 1
try:
    removed = deck.clear_slides()
except Exception as e:
    removed = None
    open_error = open_error or ("clear_slides_failed:%r" % (e,))

tpl_report = load_json(os.path.join(WORKDIR, "template_report.json"), {}) if TEMPLATE else {}
theme_fonts = tpl_report.get("theme_fonts") or deck.theme_fonts or {}
theme_colors = tpl_report.get("theme_colors") or deck.colors or {}

FONTS = {
    "title_latin": meta.get("font_title_latin") or theme_fonts.get("major_latin") or "Calibri",
    "title_ea": meta.get("font_title_ea") or theme_fonts.get("major_ea") or "Noto Sans CJK SC",
    "body_latin": meta.get("font_latin") or theme_fonts.get("minor_latin") or "Calibri",
    "body_ea": meta.get("font_ea") or theme_fonts.get("minor_ea") or "Noto Sans CJK SC",
}
if FONTS["title_ea"] in (None, ""):
    FONTS["title_ea"] = FONTS["body_ea"]
if FONTS["body_latin"] in (None, ""):
    FONTS["body_latin"] = "Calibri"

COLORS = {
    "dk1": theme_colors.get("dk1", "1F1F1F"),
    "body": "1F1F1F",
    "footer": "595959",
    "accent": theme_colors.get("accent1", "4472C4"),
}


def _hex_ok(c):
    import re

    return bool(re.fullmatch(r"[0-9A-Fa-f]{6}", c or ""))


for _k in list(COLORS):
    if not _hex_ok(COLORS[_k]):
        COLORS[_k] = {"dk1": "1F1F1F", "body": "1F1F1F", "footer": "595959", "accent": "4472C4"}[_k]

SIZES = {
    "title": int(meta.get("title_size", 28)),
    "body": list(meta.get("body_sizes", [18, 16, 14])),
}
FLOORS = {"title": 20, "body": [14, 12, 12]}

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
    # vertical text placeholders are wrong for academic decks: penalize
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
                    continue  # vertical body layouts are unsuitable; keep looking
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


# ---- slide regions ----------------------------------------------------------
def region_for(deck, spec_slide, role, lay):
    w, h = deck.w_in, deck.h_in
    ph_rect = None
    for p in lay.get("placeholders", []):
        if p.get("type") == "picture" and p.get("x") is not None:
            ph_rect = (p["x"], p["y"], p["w"], p["h"])
            break
    side = (spec_slide.get("figure") or {}).get("side", "right")
    if role == "figure" and ph_rect:
        return "picture_ph", ph_rect
    if role == "figure":
        return "full", (0.7, 1.55, w - 1.4, h - 2.65)
    if role == "two_col" or (spec_slide.get("figure") and side == "right"):
        return "right", (0.56 * w, 1.5, 0.44 * w - 0.45, h - 2.3)
    if spec_slide.get("figure") and side == "bottom":
        return "bottom", (0.7, h - 2.55, w - 1.4, 1.85)
    return "right", (0.56 * w, 1.5, 0.44 * w - 0.45, h - 2.3)


# ---- main loop --------------------------------------------------------------
log = {
    "template": TEMPLATE or None,
    "template_parse_error": open_error,
    "template_sample_slides_removed": removed,
    "backend": deck.backend,
    "inheritance": deck.inheritance,
    "slide_size_in": [deck.w_in, deck.h_in],
    "fonts": FONTS,
    "colors": COLORS,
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
    figure = ss.get("figure") or {}
    note = ss.get("note") or ""
    lay, reason = pick_layout(deck.layouts, role, ss.get("layout"))
    lay_idx = lay["idx"] if lay else 0
    slide = deck.add_slide(lay_idx)
    rec = {
        "id": sid, "role": role,
        "layout": {"idx": lay_idx, "name": lay["name"] if lay else None},
        "layout_reason": reason,
        "master": slide.master_name(),
        "deviations": [],
        "fit": {},
        "figure": None,
    }
    if open_error:
        rec["deviations"].append("template_unavailable:%s" % open_error)

    # ---- title ----------------------------------------------------------
    title_size = SIZES["title"]
    if title:
        sh = slide.set_title(title, size_pt=title_size, bold=True, color=COLORS["dk1"],
                             latin=FONTS["title_latin"], ea=FONTS["title_ea"])
        rec["title_ph_used"] = sh is not None
        if sh is None:
            rec["deviations"].append("title_placeholder_missing")
            slide.add_textbox(0.5, 0.32, deck.w_in - 1.0, 1.0,
                              [{"text": title, "bold": True}], title_size, COLORS["dk1"],
                              FONTS["title_latin"], FONTS["title_ea"], name="Title")
    else:
        rec["title_ph_used"] = False

    # ---- subtitle / meta line (cover) ------------------------------------
    sh2 = None
    sub = ""
    if role == "title":
        sub = ss.get("subtitle") or ""
        if sub:
            sh2 = slide.set_subtitle(sub, size_pt=18, color="404040",
                                     latin=FONTS["body_latin"], ea=FONTS["body_ea"])
            if sh2 is None:
                slide.add_textbox(0.5, 1.55, deck.w_in - 1.0, 0.6,
                                  [{"text": sub, "bullet": False}], 18, "404040",
                                  FONTS["body_latin"], FONTS["body_ea"], name="Subtitle")
        if meta.get("author") or meta.get("date"):
            line = "  ·  ".join(x for x in [meta.get("author"), meta.get("date")] if x)
            slide.add_textbox(0.5, deck.h_in - 0.85, deck.w_in - 1.0, 0.4,
                              [{"text": line, "bullet": False}], 14, "595959",
                              FONTS["body_latin"], FONTS["body_ea"], name="AuthorLine")

    # ---- body -------------------------------------------------------------
    body_sizes = list(SIZES["body"])
    shrunk_from = None
    if bullets and role not in ("title", "blank"):
        sh = slide.set_body(bullets, sizes=body_sizes, color=COLORS["body"],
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
        if figure and ss.get("figure", {}).get("side", "right") == "right" and role in ("content", "two_col", "figure"):
            bw = min(bw, 0.52 * deck.w_in - 0.75)
            if sh is not None and slide.resize_ph("body", w_in=bw) is not None:
                rec["deviations"].append("body_ph_resized_to_%.2fin_for_figure" % bw)
        # text fit ladder
        est = est_block_h_in(bullets, body_sizes, bw)
        orig = list(body_sizes)
        guard = 0
        while est > bh * 0.98 and guard < 6:
            if all(body_sizes[i] <= FLOORS["body"][i] for i in range(len(body_sizes))):
                break
            body_sizes = [max(FLOORS["body"][i], s - 2) for i, s in enumerate(body_sizes)]
            est = est_block_h_in(bullets, body_sizes, bw)
            guard += 1
        if body_sizes != orig:
            shrunk_from = orig
            rec["deviations"].append("size_shrunk:%s->%s" % (orig, body_sizes))
            if sh is not None:
                sh = slide.set_body(bullets, sizes=body_sizes, color=COLORS["body"],
                                    latin=FONTS["body_latin"], ea=FONTS["body_ea"])
        if est > bh * 0.98:
            rec["deviations"].append("overflow_remains:est=%.2fin>box=%.2fin" % (est, bh))
        rec["fit"] = {"box_h_in": round(bh, 2), "est_h_in": round(est, 2),
                      "overflow": est > bh * 0.98, "sizes": body_sizes, "shrunk_from": shrunk_from}
        if sh is None:
            paras = [{"text": b.get("text", ""), "level": b.get("level", 0), "bold": b.get("bold", False)}
                     for b in bullets]
            slide.add_textbox(bx, by, bw, bh, paras, body_sizes[0], COLORS["body"],
                              FONTS["body_latin"], FONTS["body_ea"], name="Body")
    else:
        rec["body_ph_used"] = None

    # ---- figure -------------------------------------------------------------
    if figure and figure.get("file"):
        fig_path = figure["file"]
        fit = figure.get("fit", "contain")
        if os.path.exists(fig_path):
            mode, region = region_for(deck, ss, role, lay)
            x, y, w, h = region
            res = slide.add_picture(fig_path, x, y, w, h, fit=fit)
            rec["figure"] = {
                "ref": figure.get("ref", ""), "file": os.path.basename(fig_path),
                "src": figure.get("src", ""), "region": mode,
                "box": [round(x, 2), round(y, 2), round(w, 2), round(h, 2)],
                "placed": res,
            }
            if mode == "picture_ph":
                rec["picture_ph_used"] = True
            else:
                rec["deviations"].append("picture_placeholder_missing")
            cap = figure.get("caption")
            if cap:
                cy = min(y + h + 0.08, deck.h_in - 0.55)
                slide.add_textbox(x, cy, w, 0.4,
                                  [{"text": cap, "bullet": False}], 12, "595959",
                                  FONTS["body_latin"], FONTS["body_ea"], name="FigCaption")
        else:
            rec["deviations"].append("figure_missing:%s" % os.path.basename(fig_path))
            mode, region = region_for(deck, ss, role, lay)
            x, y, w, h = region
            slide.add_textbox(x, y, w, h,
                              [{"text": "[图缺失: %s - %s]" % (figure.get("ref", "?"), figure.get("src", "?")),
                                "bullet": False}], 14, "808080",
                              FONTS["body_latin"], FONTS["body_ea"], name="FigMissing")
            rec["figure"] = {"ref": figure.get("ref"), "file": figure.get("file"),
                             "status": "missing", "src": figure.get("src")}

    # ---- remove unused placeholders (kill prompt text) ---------------------
    used_pic_ph = rec.get("picture_ph_used")
    slide.remove_phs("body", keep=sh if rec.get("body_ph_used") else None)
    if not used_pic_ph:
        slide.remove_phs("picture")
    slide.remove_phs("date")
    if role == "title":
        slide.remove_phs("subtitle", keep=sh2 if sub else None)

    # ---- footer + page number (template placeholders first) -----------------
    if FOOTER_ON and role not in ("title",):
        srcs = [b.get("src") for b in bullets if b.get("src")]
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
        "title": title, "figure": rec["figure"],
        "deviations": rec["deviations"],
    })

# ---- save + verify ------------------------------------------------------------
deck.save(OUT_PPTX)
log["out_pptx"] = OUT_PPTX
log["slide_count"] = len(log["slides"])
save_json(os.path.join(WORKDIR, "build_log.json"), log)
save_json(os.path.join(WORKDIR, "spec_resolved.json"), spec_resolved)

n_dev = sum(len(s["deviations"]) for s in log["slides"])
n_overflow = sum(1 for s in log["slides"] if s["fit"].get("overflow"))
print("DECK_BUILD_OK %s" % OUT_PPTX)
print("  slides=%d backend=%s inheritance=%s deviations=%d overflows=%d" % (
    log["slide_count"], deck.backend, deck.inheritance, n_dev, n_overflow))
if open_error:
    print("  WARN template not applied: %s" % open_error)
if n_overflow:
    print("  WARN overflow pages: fix by splitting/trimming bullets, then rebuild")
sys.exit(0)
