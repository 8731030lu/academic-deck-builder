# -*- coding: utf-8 -*-
"""Phase 5b: extract content from an existing starting deck and produce a
deck_spec.json skeleton for re-layout onto the target template.

Usage: python3 04b_deck_adapt.py <existing.pptx> <WORKDIR>
Writes:
  WORKDIR/deck_spec.json     (roles guessed, src/footer fields empty)
  WORKDIR/adapt_map.json     (original slide -> new slide carry record)
  WORKDIR/adapt_images/      (extracted pictures, named slideN-imgM.ext)

The orchestrating agent MUST review the skeleton, fill src (page/section
locators from the paper), fix roles, and then run 04_deck_build.py.
Requires the python-pptx backend; reports honestly otherwise.
"""
import os
import sys

_THIS = os.path.dirname(os.path.abspath(__file__))
if _THIS not in sys.path:
    sys.path.insert(0, _THIS)

import pptxlib  # noqa: E402
from common import save_json  # noqa: E402

EXISTING = os.path.abspath(sys.argv[1])
WORKDIR = os.path.abspath(sys.argv[2]) if len(sys.argv) > 2 else "/app/work"
os.makedirs(WORKDIR, exist_ok=True)

if not os.path.exists(EXISTING):
    print("DECK_ADAPT_FAIL existing deck missing: %s" % EXISTING)
    sys.exit(2)

deck = pptxlib.open_template(EXISTING)
if deck is None:
    print("DECK_ADAPT_FAIL cannot parse existing deck (python-pptx unavailable); "
          "read slide texts with unzip + XML manually or report partial")
    sys.exit(3)

img_dir = os.path.join(WORKDIR, "adapt_images")
os.makedirs(img_dir, exist_ok=True)

CT2EXT = {"image/png": ".png", "image/jpeg": ".jpg", "image/jpg": ".jpg", "image/gif": ".gif",
          "image/tiff": ".tiff", "image/bmp": ".bmp"}

slides_spec = []
adapt_map = []
total = len(deck.slides_info())
if total == 0:
    print("DECK_ADAPT_FAIL existing deck has no slides")
    sys.exit(4)

for n, slide in enumerate(deck.prs.slides, start=1):
    title = ""
    subtitle = ""
    bullets = []
    images = []
    # --- title / subtitle ---
    ph = None
    subtitle_ph = None
    for p in slide.placeholders:
        kind = pptxlib.ph_kind(p)
        if kind == "title" and not title and p.has_text_frame and p.text_frame.text.strip():
            title = p.text_frame.text.strip()
            ph = p
        elif kind == "subtitle" and not subtitle and p.has_text_frame and p.text_frame.text.strip():
            subtitle = p.text_frame.text.strip()
            subtitle_ph = p
    # --- body bullets ---
    body_ph = None
    for p in slide.placeholders:
        if pptxlib.ph_kind(p) == "body" and p.has_text_frame and p.text_frame.text.strip():
            body_ph = p
            break
    if body_ph is not None:
        for para in body_ph.text_frame.paragraphs:
            t = para.text.strip()
            if t:
                bullets.append({"text": t, "level": para.level, "src": ""})
    else:
        # other text shapes in z-order, excluding title/subtitle/footer/page num/date
        for sh in slide.shapes:
            if not sh.has_text_frame:
                continue
            t = sh.text_frame.text.strip()
            if not t or (title and t == title) or (subtitle and t == subtitle):
                continue
            if sh == ph or sh == subtitle_ph:
                continue
            for para in sh.text_frame.paragraphs:
                pt = para.text.strip()
                if pt and pt != title and pt != subtitle:
                    bullets.append({"text": pt, "level": para.level, "src": ""})
    # --- pictures ---
    sw = deck.prs.slide_width / 914400.0
    for i, sh in enumerate(slide.shapes, start=1):
        is_pic = False
        try:
            is_pic = str(sh.shape_type).find("PICTURE") >= 0
        except Exception:
            pass
        if not is_pic:
            continue
        try:
            blob = sh.image.blob
            ext = CT2EXT.get(sh.image.content_type, ".png")
            fname = "slide%02d-img%d%s" % (n, i, ext)
            with open(os.path.join(img_dir, fname), "wb") as f:
                f.write(blob)
            cx = (sh.left + sh.width / 2.0) / 914400.0
            side = "right" if cx > sw * 0.5 else "left"
            if sh.width / max(1.0, sh.height) > 2.0:
                side = "bottom"
            images.append({"file": os.path.join(img_dir, fname), "ref": "", "caption": "",
                           "src": "", "fit": "contain", "side": side,
                           "orig": {"w_in": round(sh.width / 914400.0, 2),
                                    "h_in": round(sh.height / 914400.0, 2)}})
        except Exception as e:
            images.append({"file": None, "ref": "", "src": "", "status": "extract_failed:%r" % (e,)})
    # --- notes ---
    note = ""
    try:
        if slide.has_notes_slide:
            note = slide.notes_slide.notes_text_frame.text.strip()
    except Exception:
        pass
    # --- role ---
    if n == 1:
        role = "title"
    elif not bullets and not images and title:
        role = "section"
    elif images and bullets:
        role = "two_col"
    elif images:
        role = "figure"
    elif not bullets and not title:
        role = "blank"
    elif n == total:
        role = "closing"
    else:
        role = "content"
    slides_spec.append({
        "id": n, "role": role, "layout": None, "title": title, "title_src": "",
        "subtitle": subtitle if role == "title" else None,
        "bullets": bullets,
        "figure": images[0] if len(images) == 1 else None,
        "figures": images if len(images) > 1 else None,
        "note": note, "footer": "", "adapted_from": n,
    })
    adapt_map.append({"original_slide": n, "new_id": n, "role": role, "title": title[:80],
                      "n_bullets": len(bullets), "n_images": len(images), "notes_chars": len(note),
                      "layout_orig": slide.slide_layout.name if slide.slide_layout is not None else None})

spec = {
    "meta": {
        "source_existing_deck": EXISTING,
        "adapted": True,
        "note": "src fields empty - agent must fill from the paper before 04_deck_build.py",
    },
    "slides": slides_spec,
}
save_json(os.path.join(WORKDIR, "deck_spec.json"), spec)
save_json(os.path.join(WORKDIR, "deck_spec.adapted.json"), spec)
save_json(os.path.join(WORKDIR, "adapt_map.json"), {"deck": EXISTING, "slides": adapt_map})
print("DECK_ADAPT_OK %s" % os.path.join(WORKDIR, "deck_spec.json"))
print("  slides=%d images=%d" % (
    len(slides_spec),
    sum((1 if s.get("figure") else 0) + len(s.get("figures") or []) for s in slides_spec)))
print("  NEXT: agent fills src/footer/ref fields, then runs 04_deck_build.py")
sys.exit(0)
