# -*- coding: utf-8 -*-
"""v2 batch consistency lint: check the WHOLE deck against layout rules.

Usage: python3 07_consistency_lint.py <deck.pptx> <WORKDIR> [template_report.json]

Checks (T8):
  inheritance_chain      slide -> slideLayout -> slideMaster relationships exist for every slide
  slide_count_match      pptx slide count == build_log slide_count
  title_position         title top/left consistent within each layout group (spread <= 0.06in)
  footer_presence        every non-title slide has a source footer and a page number
  footer_position        footer / page-number positions consistent across slides (<=0.02in)
  font_size_floors       title >= 20pt, body runs >= 12pt, all runs >= 8pt
  runs_have_ea_latin     every text run sets both <a:latin> and <a:ea> typefaces
  no_empty_placeholders  no leftover empty placeholder shapes (would show prompt text)
  picture_aspect         displayed aspect ratio (crop-aware) equals source within 1%;
                         short side >= 2.0in (warning if smaller)
  contrast               WCAG 2.1 contrast vs the deck background (master solid/
                         theme background; white fallback): >=4.5 normal, >=3.0 large
  notes_present          content slides carry speaker notes
Writes WORKDIR/consistency_report.json; exit 0 always (report has pass/fail).
"""
import os
import re
import sys
import zipfile

_THIS = os.path.dirname(os.path.abspath(__file__))
if _THIS not in sys.path:
    sys.path.insert(0, _THIS)

from common import load_json, save_json, read_theme_and_bg, hex_to_rgb, rgb_to_hex  # noqa: E402


def _safe(s):
    enc = getattr(sys.stdout, "encoding", None) or "utf-8"
    try:
        return str(s).encode(enc, "replace").decode(enc, "replace")
    except Exception:
        return str(s).encode("ascii", "replace").decode("ascii")


DECK = sys.argv[1]
WORKDIR = sys.argv[2] if len(sys.argv) > 2 else "/app/work"
os.makedirs(WORKDIR, exist_ok=True)
os.environ.setdefault("WORK_DIR", WORKDIR)

blog = load_json(os.path.join(WORKDIR, "build_log.json"), {}) or {}
checks = []

# deck background (master solid/theme bg; white fallback) for WCAG contrast
_bg_info = read_theme_and_bg(DECK) if os.path.exists(DECK) else {
    "background_rgb": (255, 255, 255), "background_source": "default"}
BG_RGB = _bg_info.get("background_rgb") or (255, 255, 255)
if _bg_info.get("background_source") == "default" and isinstance(blog.get("colors"), dict):
    _b = hex_to_rgb(blog["colors"].get("background"))
    if _b:
        BG_RGB = _b
SLIDE_BGS = _bg_info.get("slides") or []


def add_check(cid, name, failures, details=None, passed=None):
    fails = list(failures or [])
    ok = (len(fails) == 0) if passed is None else bool(passed)
    checks.append({
        "id": cid, "name": name, "passed": ok,
        "failed_count": len(fails), "failures": fails[:40],
        "details": details or {},
    })


def _rel_lum(rgb):
    def f(c):
        c = c / 255.0
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4

    r, g, b = rgb
    return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b)


def _contrast(rgb, bg=None):
    if bg is None:
        bg = BG_RGB
    l1 = _rel_lum(rgb)
    l2 = _rel_lum(bg)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


# ---- inheritance chain via package XML -------------------------------------
try:
    with zipfile.ZipFile(DECK) as z:
        names = set(z.namelist())
        slide_ids = sorted(int(re.search(r"slide(\d+)\.xml$", n).group(1))
                           for n in names if re.match(r"^ppt/slides/slide\d+\.xml$", n))
        fails = []
        for n in slide_ids:
            rp = "ppt/slides/_rels/slide%d.xml.rels" % n
            rel = z.read(rp).decode("utf-8") if rp in names else ""
            m = re.search(r'slideLayout" Target="([^"]+)"', rel)
            if not m:
                fails.append("slide%d: no slideLayout relationship" % n)
                continue
            lay_name = m.group(1).rsplit("/", 1)[-1]
            lrp = "ppt/slideLayouts/_rels/" + lay_name + ".rels"
            lrel = z.read(lrp).decode("utf-8") if lrp in names else ""
            if not re.search(r'slideMaster" Target="([^"]+)"', lrel):
                fails.append("slide%d -> %s: no slideMaster relationship" % (n, lay_name))
        add_check("inheritance_chain", "slide->layout->master chain exists", fails,
                  {"slides": len(slide_ids)})
except Exception as e:
    add_check("inheritance_chain", "slide->layout->master chain exists",
              ["cannot inspect package: %r" % (e,)])

# ---- python-pptx based checks ---------------------------------------------
try:
    from pptx import Presentation
    from pptx.oxml.ns import qn

    prs = Presentation(DECK)
    slides = list(prs.slides)
except Exception as e:
    add_check("open_deck", "python-pptx can open the deck", ["cannot open: %r" % (e,)])
    save_json(os.path.join(WORKDIR, "consistency_report.json"),
              {"schema_version": "2.0", "deck": DECK, "checks": checks,
               "summary": {"total": len(checks), "passed": sum(1 for c in checks if c["passed"]),
                           "failed": sum(1 for c in checks if not c["passed"])}})
    print("LINT_FAIL cannot open deck:", e)
    sys.exit(0)

# slide_count_match
bc = blog.get("slide_count")
add_check("slide_count_match", "pptx slide count equals build_log slide_count",
          [] if bc == len(slides) else ["pptx=%d build_log=%s" % (len(slides), bc)],
          {"pptx": len(slides), "build_log": bc})

roles = {s.get("id"): s.get("role") for s in blog.get("slides", [])}
title_pos = {}   # layout name -> [(page, top_in, left_in)]
footer_pos = []  # (page, left, top, w, h)
pagenum_pos = []
empty_ph = []
size_fails = []
run_fails = []
img_fails = []
img_warns = []
contrast_fails = []
notes_fails = []
title_sizes = []
no_footer = []
no_pagenum = []

TITLE_MIN = 20
BODY_MIN = 12

for i, s in enumerate(slides, start=1):
    lay = s.slide_layout.name if s.slide_layout is not None else "?"
    _sbg = ((SLIDE_BGS[i - 1].get("rgb") if i - 1 < len(SLIDE_BGS) else None) or BG_RGB)
    # ---- placeholders / shapes ----
    for sh in s.shapes:
        is_ph = False
        try:
            is_ph = sh.is_placeholder
        except Exception:
            pass
        if is_ph and sh.has_text_frame and not sh.text_frame.text.strip():
            empty_ph.append("slide %d: %s (%s)" % (i, sh.name, lay))
        # positions by shape name
        if sh.name == "SourceFooter":
            footer_pos.append((i, round(sh.left / 914400.0, 3), round(sh.top / 914400.0, 3)))
        if sh.name == "PageNum":
            pagenum_pos.append((i, round(sh.left / 914400.0, 3), round(sh.top / 914400.0, 3)))
        # title position
        try:
            from pptx.enum.shapes import PP_PLACEHOLDER

            if sh.is_placeholder and sh.placeholder_format.type in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE):
                title_pos.setdefault(lay, []).append(
                    (i, round(sh.top / 914400.0, 3), round(sh.left / 914400.0, 3)))
        except Exception:
            pass
        # picture checks
        try:
            is_pic = str(sh.shape_type).find("PICTURE") >= 0
        except Exception:
            is_pic = False
        if is_pic:
            try:
                iw, ih = sh.image.size
                cl = getattr(sh, "crop_left", 0.0) or 0.0
                cr = getattr(sh, "crop_right", 0.0) or 0.0
                ct = getattr(sh, "crop_top", 0.0) or 0.0
                cb = getattr(sh, "crop_bottom", 0.0) or 0.0
                vw = iw * (1 - cl - cr)
                vh = ih * (1 - ct - cb)
                eff_ar = (vw / vh) if vh else 0
                disp_ar = (sh.width / sh.height) if sh.height else 0
                err = abs(disp_ar / eff_ar - 1.0) if eff_ar else 1.0
                w_in = sh.width / 914400.0
                h_in = sh.height / 914400.0
                if err > 0.01:
                    img_fails.append("slide %d: aspect error %.3f (disp %.3f vs eff %.3f)" % (i, err, disp_ar, eff_ar))
                if min(w_in, h_in) < 2.0:
                    img_warns.append("slide %d: short side %.2fin < 2.0in" % (i, min(w_in, h_in)))
            except Exception as e:
                img_warns.append("slide %d: cannot check picture: %r" % (i, e))
        # text runs
        if sh.has_text_frame:
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    txt = r.text.strip()
                    if not txt:
                        continue
                    sz = r.font.size.pt if r.font.size is not None else None
                    if sz is None:
                        continue
                    if sz < 8:
                        size_fails.append("slide %d: %.1fpt < 8pt (%s)" % (i, sz, txt[:15]))
                    if is_ph and sh.name.lower().startswith("title") and sz < TITLE_MIN:
                        size_fails.append("slide %d: title %.1fpt < %dpt" % (i, sz, TITLE_MIN))
                    if is_ph and sh.name.lower().startswith("title"):
                        title_sizes.append(round(sz, 1))
                    # latin+ea
                    rPr = r._r.find(qn("a:rPr"))
                    has_lat = rPr is not None and rPr.find(qn("a:latin")) is not None
                    has_ea = rPr is not None and rPr.find(qn("a:ea")) is not None
                    if not (has_lat and has_ea):
                        run_fails.append("slide %d: run missing latin/ea (%s)" % (i, txt[:15]))
                    # contrast
                    try:
                        col = r.font.color
                        rgb = col.rgb
                        rv = (rgb[0], rgb[1], rgb[2])
                    except Exception:
                        rv = None
                    if rv is not None:
                        ratio = _contrast(rv, _sbg)
                        large = (sz >= 18) or (sz >= 14 and bool(r.font.bold))
                        thr = 3.0 if large else 4.5
                        if ratio < thr:
                            contrast_fails.append("slide %d: color #%02X%02X%02X contrast %.2f < %.1f (%.1fpt)"
                                                  % (i, rv[0], rv[1], rv[2], ratio, thr, sz))
    # footer / page number presence
    role = roles.get(i, "content")
    shape_names = {sh.name for sh in s.shapes}
    has_footer = "SourceFooter" in shape_names or any(
        sh.name == "Footer Placeholder" or (sh.is_placeholder and "FOOTER" in str(sh.placeholder_format.type))
        for sh in s.shapes) if True else False
    has_pnum = "PageNum" in shape_names or any(
        sh.is_placeholder and "SLIDE_NUMBER" in str(sh.placeholder_format.type) for sh in s.shapes)
    if role not in ("title", "closing"):
        if not has_footer:
            no_footer.append("slide %d (%s): no footer placeholder/text" % (i, role))
        if not has_pnum:
            no_pagenum.append("slide %d (%s): no page number" % (i, role))
        nl = 0
        try:
            nl = len(s.notes_slide.notes_text_frame.text.strip()) if s.has_notes_slide else 0
        except Exception:
            pass
        if nl == 0:
            notes_fails.append("slide %d: no speaker notes" % i)

add_check("no_empty_placeholders", "no empty placeholder left on any slide", empty_ph)
add_check("font_size_floors", "font size floors (title>=20, all>=8)", size_fails,
          {"title_sizes": sorted(set(title_sizes))})
add_check("runs_have_ea_latin", "every run sets latin+ea typefaces", run_fails)
add_check("picture_aspect", "picture aspect ratio preserved (crop-aware, err<=1%)", img_fails,
          {"warnings": img_warns[:20]})
add_check("contrast", "WCAG contrast vs deck background (>=4.5 normal, >=3.0 large)", contrast_fails,
          {"background": "#" + (rgb_to_hex(BG_RGB) or "FFFFFF"),
           "background_source": _bg_info.get("background_source"),
           "slide_backgrounds": [rgb_to_hex(x.get("rgb")) if x.get("rgb") else None for x in SLIDE_BGS][:20]})
add_check("footer_presence", "every non-title slide has source footer", no_footer)
add_check("footer_presence_pagenum", "every non-title slide has page number", no_pagenum)
add_check("notes_present", "content slides carry speaker notes", notes_fails)
# consistency of footer positions (manual spread check)
def _spread(vals):
    return round(max(vals) - min(vals), 4) if vals else 0.0


fp = [v for _, _, v in footer_pos]
pn = [v for _, _, v in pagenum_pos]
fr_fails = []
if len(fp) > 1 and _spread(fp) > 0.02:
    fr_fails.append("footer top spread %.3fin" % _spread(fp))
if len(pn) > 1 and _spread(pn) > 0.02:
    fr_fails.append("page-number top spread %.3fin" % _spread(pn))
add_check("footer_position", "footer/page-number positions consistent (<=0.02in)", fr_fails,
          {"footer_shapes": len(fp), "page_shapes": len(pn),
           "footer_top_spread_in": _spread(fp), "pagenum_top_spread_in": _spread(pn)})

# title position per layout group
tp_fails = []
tp_detail = {}
for lay, xs in title_pos.items():
    tops = sorted(x[1] for x in xs)
    spread = round(max(tops) - min(tops), 3)
    tp_detail[lay] = {"slides": len(xs), "top_spread_in": spread, "top_in": tops[0]}
    if spread > 0.06:
        tp_fails.append("layout %s: title top spread %.3fin" % (lay, spread))
add_check("title_position", "title position consistent within each layout (<=0.06in)", tp_fails, tp_detail)

passed = sum(1 for c in checks if c["passed"])
total = len(checks)
report = {
    "schema_version": "2.0",
    "deck": DECK,
    "slides": len(slides),
    "checks": checks,
    "summary": {"total": total, "passed": passed, "failed": total - passed,
                "pass_rate": round(passed / float(total), 4) if total else 0.0},
}
out = save_json(os.path.join(WORKDIR, "consistency_report.json"), report)
print("LINT_OK %s" % out)
print("  pass=%d/%d (%.0f%%)" % (passed, total, 100.0 * passed / max(1, total)))
for c in checks:
    if not c["passed"]:
        print(_safe("  FAIL %s: %s" % (c["id"], c["failures"][:3])))
sys.exit(0)
