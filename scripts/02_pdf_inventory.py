# -*- coding: utf-8 -*-
"""Phase 2: per-page text + figure/image inventory of the source paper PDF.

Usage: python3 02_pdf_inventory.py <paper.pdf> <WORKDIR> [--no-previews]
Writes pdf_report.json:
  - page_count, per-page char counts + 600-char text previews,
  - full_text (joined, for number cross-checking),
  - figures: images >= 150pt with page/bbox when PyMuPDF is available; when
    PyMuPDF is missing, a pypdf fallback reads page content streams (q/Q/cm/Do),
    computes placement bboxes in page points, saves used images under
    WORKDIR/figures/ (deduped by SHA-1) and fills the same figure inventory
    with source="pypdf" (bbox_source="pypdf_content_stream");
  - low_text_pages (scan candidates -> OCR),
  - extracted image files under WORKDIR/figures/,
  - page PNG previews under WORKDIR/pages/ (pdf-render tool) for visual checks.
Everything degrades gracefully: pdftotext -> pypdf -> fitz; fitz -> pypdf
(content-stream placement + extraction) -> page previews only.
"""
import os
import re
import sys

_THIS = os.path.dirname(os.path.abspath(__file__))
if _THIS not in sys.path:
    sys.path.insert(0, _THIS)

from common import run, save_json, which  # noqa: E402

ARGS = sys.argv[1:]
PDF = ARGS[0]
WORKDIR = ARGS[1] if len(ARGS) > 1 else "/app/work"
NO_PREVIEWS = "--no-previews" in ARGS
os.makedirs(WORKDIR, exist_ok=True)

report = {"pdf": PDF, "pages": [], "figures": [], "low_text_pages": [], "page_count": None}

# ---- page count ----------------------------------------------------------
pypdf_reader = None
try:
    from pypdf import PdfReader

    pypdf_reader = PdfReader(PDF)
    page_count = len(pypdf_reader.pages)
except Exception:
    try:
        import fitz

        page_count = fitz.open(PDF).page_count
    except Exception:
        pass
pdftotext_bin = which(["pdftotext"])
pdftoppm_bin = which(["pdftoppm"])
if page_count is None and pdftotext_bin:
    code, out, _ = run([pdftotext_bin, "-layout", PDF, "-"], timeout=300)
    if code == 0:
        page_count = out.count("\f") + 1
if page_count is None:
    save_json(os.path.join(WORKDIR, "pdf_report.json"),
              {"pdf": PDF, "error": "cannot determine page count (pypdf/fitz/pdftotext all missing)"})
    print("PDF_INVENTORY_FAIL cannot read pdf")
    sys.exit(2)
report["page_count"] = page_count

# ---- optional PyMuPDF (image bboxes) --------------------------------------
fitz_doc = None
try:
    import fitz

    fitz_doc = fitz.open(PDF)
except Exception:
    pass

fig_dir = os.path.join(WORKDIR, "figures")
os.makedirs(fig_dir, exist_ok=True)
pypdf_seen_hash = {}


def _mat_mul(m, n):
    """Multiply two PDF affine matrices [a,b,c,d,e,f] (m then n)."""
    return [
        m[0] * n[0] + m[1] * n[2],
        m[0] * n[1] + m[1] * n[3],
        m[2] * n[0] + m[3] * n[2],
        m[2] * n[1] + m[3] * n[3],
        m[4] * n[0] + m[5] * n[2] + n[4],
        m[4] * n[1] + m[5] * n[3] + n[5],
    ]


def _pypdf_image_placements(page_obj, reader):
    """pypdf fallback: image XObject placements from page content streams.

    Tracks q/Q/cm CTM and records each /Name Do of an image XObject with a
    top-left-origin bbox in PDF points (same convention as PyMuPDF). Returns
    {xobject_name: {bbox, w_pt, h_pt}}; empty dict when parsing fails.
    """
    out = {}
    try:
        from pypdf.generic import ContentStream
        page_h = float(page_obj.mediabox.height)
        cs = ContentStream(page_obj.get_contents(), reader)
        ctm = [1.0, 0.0, 0.0, 1.0, 0.0, 0.0]
        stack = []
        res = page_obj.get("/Resources")
        if hasattr(res, "get_object"):
            res = res.get_object()
        xobjs = (res or {}).get("/XObject") or {}
        img_names = set()
        try:
            for nm, ref in xobjs.items():
                obj = ref.get_object() if hasattr(ref, "get_object") else ref
                if str(obj.get("/Subtype")) == "/Image":
                    img_names.add(str(nm).lstrip("/"))
        except Exception:
            pass
        if not img_names:
            return out
        for operands, operator in cs.operations:
            if operator == b"q":
                stack.append(list(ctm))
            elif operator == b"Q":
                if stack:
                    ctm = stack.pop()
            elif operator == b"cm":
                try:
                    vals = [float(x) for x in operands[:6]]
                    if len(vals) == 6:
                        ctm = _mat_mul(ctm, vals)
                except Exception:
                    pass
            elif operator == b"Do":
                try:
                    nm = str(operands[0]).lstrip("/")
                except Exception:
                    continue
                if nm not in img_names:
                    continue
                pts = []
                for ux, uy in ((0, 0), (1, 0), (0, 1), (1, 1)):
                    px = ctm[0] * ux + ctm[2] * uy + ctm[4]
                    py = ctm[1] * ux + ctm[3] * uy + ctm[5]
                    pts.append((px, py))
                xs = [p[0] for p in pts]
                ys = [p[1] for p in pts]
                x0, x1 = min(xs), max(xs)
                y0_pdf, y1_pdf = min(ys), max(ys)
                out[nm] = {
                    "bbox": [round(x0, 1), round(page_h - y1_pdf, 1),
                             round(x1, 1), round(page_h - y0_pdf, 1)],
                    "w_pt": round(x1 - x0, 1), "h_pt": round(y1_pdf - y0_pdf, 1),
                }
    except Exception:
        return out
    return out


all_text = []
for n in range(1, page_count + 1):
    page = {"n": n, "chars": 0, "text_preview": "", "images": []}
    if pypdf_reader is not None:
        try:
            mb = pypdf_reader.pages[n - 1].mediabox
            page["w_pt"], page["h_pt"] = round(float(mb.width), 2), round(float(mb.height), 2)
        except Exception:
            pass
    elif fitz_doc is not None:
        try:
            rct = fitz_doc[n - 1].rect
            page["w_pt"], page["h_pt"] = round(float(rct.width), 2), round(float(rct.height), 2)
        except Exception:
            pass
    text = ""
    if pdftotext_bin:
        code, out, _ = run([pdftotext_bin, "-f", str(n), "-l", str(n), "-layout", PDF, "-"], timeout=120)
        if code == 0:
            text = out
    if not text.strip():
        try:
            from pypdf import PdfReader

            text = PdfReader(PDF).pages[n - 1].extract_text() or ""
        except Exception:
            pass
    if not text.strip() and fitz_doc is not None:
        try:
            text = fitz_doc[n - 1].get_text()
        except Exception:
            pass
    page["chars"] = len(text)
    page["text_preview"] = text[:600]
    page["text"] = text[:20000]
    if fitz_doc is not None:
        try:
            for img in fitz_doc[n - 1].get_images(full=True):
                rec = {"xref": img[0], "w": img[2], "h": img[3]}
                try:
                    rects = fitz_doc[n - 1].get_image_rects(img[0])
                    if rects:
                        r = rects[0]
                        rec.update({"x": round(r.x0, 1), "y": round(r.y0, 1),
                                    "x1": round(r.x1, 1), "y1": round(r.y1, 1)})
                    else:
                        rec["no_bbox"] = True
                except Exception:
                    rec["no_bbox"] = True
                page["images"].append(rec)
        except Exception:
            pass
    elif pypdf_reader is not None:
        try:
            import hashlib

            page_obj = pypdf_reader.pages[n - 1]
            placements = _pypdf_image_placements(page_obj, pypdf_reader)
            if placements:
                imgs = {}
                try:
                    for im in page_obj.images:
                        stem = str(getattr(im, "name", "")).rsplit(".", 1)[0]
                        imgs[stem] = im
                except Exception:
                    pass
                for nm, pl in placements.items():
                    im = imgs.get(nm)
                    if im is None:
                        continue
                    try:
                        pil = im.image
                        px = pil.size
                    except Exception:
                        continue
                    try:
                        data = getattr(im, "data", b"") or b""
                        hh = hashlib.sha1(data if data else pil.tobytes()).hexdigest()[:12]
                        fname = pypdf_seen_hash.get(hh)
                        if not fname:
                            safe = re.sub(r"[^A-Za-z0-9_.-]", "_", nm)[:24]
                            fname = "fig-p%02d-%s-%s.png" % (n, safe, hh[:6])
                            pil.save(os.path.join(fig_dir, fname), format="PNG")
                            pypdf_seen_hash[hh] = fname
                    except Exception:
                        continue
                    bbox = pl["bbox"]
                    page["images"].append({
                        "name": nm, "w": px[0], "h": px[1], "px": [px[0], px[1]],
                        "x": bbox[0], "y": bbox[1], "x1": bbox[2], "y1": bbox[3],
                        "file": fname, "source": "pypdf", "bbox_source": "pypdf_content_stream",
                    })
        except Exception:
            pass
    report["pages"].append(page)
    if len(text.strip()) < 60:
        report["low_text_pages"].append(n)
    all_text.append(text)

report["full_text"] = "\n".join(all_text)

# ---- figure inventory -----------------------------------------------------
full_page_imgs = []
for p in report["pages"]:
    page_area = float(p.get("w_pt") or 612.0) * float(p.get("h_pt") or 792.0)
    for i, im in enumerate(p["images"]):
        if im.get("source") == "pypdf":
            bw = round(im.get("x1", 0) - im.get("x", 0), 1)
            bh = round(im.get("y1", 0) - im.get("y", 0), 1)
            include = max(bw, bh) >= 120 and min(bw, bh) >= 40
            size_pt = [bw, bh]
            bbox = [im.get("x"), im.get("y"), im.get("x1"), im.get("y1")]
        else:
            include = im.get("no_bbox") or (im.get("w", 0) >= 150 and im.get("h", 0) >= 150)
            size_pt = [im.get("w"), im.get("h")]
            bbox = None if im.get("no_bbox") else [im["x"], im["y"], im["x1"], im["y1"]]
        if include and bbox:
            area_ratio = max(0.0, (bbox[2] - bbox[0]) * (bbox[3] - bbox[1])) / page_area
            if area_ratio > 0.75:
                # A full-page image is a scanned/background page, not a figure:
                # keep it out of figures[] so caption-anchored page cropping can run.
                full_page_imgs.append({"page": p["n"], "bbox": bbox,
                                       "file": im.get("file"), "area_ratio": round(area_ratio, 3)})
                include = False
        if include:
            report["figures"].append({
                "page": p["n"], "img": i, "xref": im.get("xref"),
                "bbox": bbox, "size_pt": size_pt,
                "px": im.get("px") or [im.get("w"), im.get("h")],
                "file": im.get("file"),
                "source": im.get("source", "pymupdf"),
                "bbox_source": im.get("bbox_source", "pymupdf" if bbox else None),
            })
if full_page_imgs:
    report["full_page_images"] = full_page_imgs

# ---- extract embedded images ----------------------------------------------
saved = 0
report["figure_extraction"] = "none"
if fitz_doc is not None:
    report["figure_extraction"] = "pymupdf"
    seen = set()
    try:
        for pno in range(fitz_doc.page_count):
            for im in fitz_doc[pno].get_images(full=True):
                xref = im[0]
                if xref in seen:
                    continue
                seen.add(xref)
                try:
                    pix = fitz.Pixmap(fitz_doc, xref)
                    if pix.n - pix.alpha > 3:
                        try:
                            pix = fitz.Pixmap(fitz.csRGB, pix)
                        except Exception:
                            try:
                                pix = fitz.Pixmap(fitz.PixelSpace.rgb, pix)
                            except Exception:
                                pass
                    saved += 1
                    pix.save(os.path.join(fig_dir, "fig-%03d.png" % saved))
                except Exception:
                    pass
    except Exception:
        pass
elif pypdf_seen_hash:
    report["figure_extraction"] = "pypdf_fallback"
    saved = len(set(pypdf_seen_hash.values()))
report["figures_dir"] = fig_dir
report["figures_saved"] = saved

# ---- caption-anchored page crops (vector / scanned / no-image figures) ------
# When a page has a Fig./图 caption but no extracted image figure (vector plots
# or scanned pages), crop the region above the caption from a 150-dpi page PNG.
# Heuristic with explicit confidence/needs_review; never overwrites real bboxes.
CAP_RE = re.compile(r"(?:Fig(?:ure)?\.?\s*(\d+)|图\s*(\d+))", re.I)


def _bbox_pages_from_xml(xml):
    out = []
    for pm in re.finditer(r"<page\b([^>]*)>(.*?)</page>", xml, re.S):
        attrs, body = pm.group(1), pm.group(2)
        wm = re.search(r'width="([0-9.]+)"', attrs)
        hm = re.search(r'height="([0-9.]+)"', attrs)
        words = []
        for wm2 in re.finditer(r"<word\b([^>]*)>(.*?)</word>", body, re.S):
            a, txt = wm2.group(1), wm2.group(2)
            mv = re.search(r'xMin="([0-9.]+)"\s+yMin="([0-9.]+)"\s+xMax="([0-9.]+)"\s+yMax="([0-9.]+)"', a)
            if not mv:
                continue
            words.append((float(mv.group(1)), float(mv.group(2)), float(mv.group(3)),
                          float(mv.group(4)), txt))
        out.append({"w": float(wm.group(1)) if wm else 0.0,
                    "h": float(hm.group(1)) if hm else 0.0, "words": words})
    return out


def _cluster_lines(words):
    lines = []
    for w in sorted(words, key=lambda x: (x[1], x[0])):
        if not lines or abs(w[1] - lines[-1]["y0"]) > 4.0:
            lines.append({"y0": w[1], "y1": w[3], "words": [w]})
        else:
            ln = lines[-1]
            ln["words"].append(w)
            ln["y0"] = min(ln["y0"], w[1])
            ln["y1"] = max(ln["y1"], w[3])
    for ln in lines:
        ln["x0"] = min(w[0] for w in ln["words"])
        ln["x1"] = max(w[2] for w in ln["words"])
        ln["text"] = " ".join(w[4] for w in ln["words"])
    return lines


def _caption_crops():
    if not (pdftotext_bin and pdftoppm_bin):
        return 0
    code, xml, _ = run([pdftotext_bin, "-bbox", "-enc", "UTF-8", PDF, "-"], timeout=300)
    if code != 0 or not xml:
        return 0
    pages = _bbox_pages_from_xml(xml)
    # pages that already have a real non-fullpage figure are skipped
    covered_pages = set()
    for f in report["figures"]:
        if f.get("bbox") and f.get("page"):
            covered_pages.add(f["page"])
    added = 0
    try:
        from PIL import Image
    except Exception:
        return 0
    for pno, pg in enumerate(pages, start=1):
        if pno in covered_pages:
            continue
        W, H = pg["w"], pg["h"]
        if W <= 0 or H <= 0:
            continue
        lines = _cluster_lines(pg["words"])
        # Split a merged baseline row on wide horizontal gaps (>8% page width)
        # so a left-column caption is not merged with right-column body text.
        caps = []
        for ln in lines:
            ws = sorted(ln["words"], key=lambda w: w[0])
            groups, cur = [], []
            for wd in ws:
                if cur and wd[0] - max(x[2] for x in cur) > 0.08 * W:
                    groups.append(cur)
                    cur = [wd]
                else:
                    cur.append(wd)
            if cur:
                groups.append(cur)
            for gw in groups:
                if not gw:
                    continue
                text = " ".join(w[4] for w in gw)
                if CAP_RE.search(text):
                    caps.append({"words": gw, "text": text,
                                 "x0": min(w[0] for w in gw), "x1": max(w[2] for w in gw),
                                 "y0": min(w[1] for w in gw), "y1": max(w[3] for w in gw)})
        if not caps:
            continue
        tmp_base = os.path.join(fig_dir, "_crop_p%02d" % pno)
        rc, _o, _e = run([pdftoppm_bin, "-f", str(pno), "-l", str(pno), "-singlefile",
                          "-png", "-r", "150", PDF, tmp_base], timeout=180)
        png_path = tmp_base + ".png"
        if rc != 0 or not os.path.exists(png_path):
            continue
        try:
            im = Image.open(png_path).convert("RGB")
            sx, sy = im.width / float(W), im.height / float(H)
        except Exception:
            continue
        for cap in caps[:2]:
            m = CAP_RE.search(cap["text"])
            if not m:
                continue
            refnum = m.group(1) or m.group(2)
            cap_y0 = cap["y0"]
            # find the last dense text line above the caption (body text, not axis ticks)
            dense = []
            for ln in lines:
                if ln["y1"] >= cap_y0 - 12:
                    continue
                txt = ln["text"].strip()
                if len(ln["words"]) >= 4 or len(txt) >= 24:
                    dense.append(ln)
            # Column bounds: default to full content width. Only when the page
            # clearly has two text columns above the caption do we restrict to
            # the caption's column; a short caption must not clip a wide figure.
            # Word-level bboxes are used because pdftotext may merge left/right
            # column lines sharing the same baseline into one text line.
            cap_cx = 0.5 * (cap["x0"] + cap["x1"])
            cap_w = cap["x1"] - cap["x0"]
            words_above = [wd for ln in lines for wd in ln["words"]
                           if wd[3] < cap_y0 - 12]
            l_words = [wd for wd in words_above
                       if 0.5 * (wd[0] + wd[2]) < 0.5 * W and wd[2] < 0.55 * W]
            r_words = [wd for wd in words_above
                       if 0.5 * (wd[0] + wd[2]) > 0.5 * W and wd[0] > 0.45 * W]
            cross_words = [wd for wd in words_above
                           if wd[0] < 0.5 * W and wd[2] > 0.5 * W]
            mid_words = [wd for wd in words_above
                         if 0.44 * W < 0.5 * (wd[0] + wd[2]) < 0.56 * W]
            total_words = len(words_above)
            two_col = (len(l_words) >= 8 and len(r_words) >= 8 and total_words > 0
                       and len(cross_words) <= max(4, 0.12 * total_words)
                       and len(mid_words) <= max(2, 0.10 * total_words))
            if cap_w > 0.55 * W or not two_col:
                x0, x1 = 0.05 * W, 0.95 * W
            else:
                col_words = l_words if cap_cx < 0.5 * W else r_words
                if col_words:
                    x0 = min(cap["x0"], min(wd[0] for wd in col_words)) - 8
                    x1 = max(cap["x1"], max(wd[2] for wd in col_words)) + 8
                else:
                    x0, x1 = max(0.03 * W, cap["x0"] - 12), min(0.97 * W, cap["x1"] + 12)
                x0 = max(0.03 * W, x0)
                x1 = min(0.97 * W, x1)
                if (x1 - x0) < 0.25 * W:
                    x0, x1 = 0.05 * W, 0.95 * W
            dense_top = [ln for ln in dense
                         if ln["x1"] > x0 + 4 and ln["x0"] < x1 - 4]
            if dense_top:
                top = min(dense_top[-1]["y1"] + 6, cap_y0 - 12)
            else:
                top = max(0.04 * H, cap_y0 - 0.50 * H)
            bottom = max(top + 24, cap_y0 - 5)
            if (cap_y0 - top) < 0.12 * H:
                top = max(0.04 * H, cap_y0 - 0.45 * H)
            # crop
            l = int(max(0, x0 * sx))
            r = int(min(im.width, x1 * sx))
            t = int(max(0, top * sy))
            b = int(min(im.height, bottom * sy))
            if r - l < 60 or b - t < 40:
                continue
            crop = im.crop((l, t, r, b))
            fname = "fig-p%02d-crop-fig%s.png" % (pno, re.sub(r"\D", "", refnum) or "x")
            fpath = os.path.join(fig_dir, fname)
            crop.save(fpath, format="PNG")
            report["figures"].append({
                "page": pno, "img": len(report["figures"]), "xref": None,
                "bbox": [round(x0, 1), round(top, 1), round(x1, 1), round(bottom, 1)],
                "size_pt": [round(x1 - x0, 1), round(bottom - top, 1)],
                "px": [crop.width, crop.height], "file": fname,
                "source": "page_crop", "bbox_source": "caption_anchor",
                "ref": "Fig. %s" % refnum, "caption": cap["text"][:120],
                "confidence": 0.5, "needs_review": True,
            })
            added += 1
    try:
        for fn in os.listdir(fig_dir):
            if fn.startswith("_crop_p") and fn.endswith(".png"):
                os.remove(os.path.join(fig_dir, fn))
    except Exception:
        pass
    return added


_crop_saved = _caption_crops()
if _crop_saved:
    base = report.get("figure_extraction") or "none"
    report["figure_extraction"] = "page_crop" if base == "none" else (base + "+page_crop")
    report["figures_saved"] = saved + _crop_saved
    report["caption_crops"] = _crop_saved

# ---- page previews --------------------------------------------------------
if pdftoppm_bin and not NO_PREVIEWS:
    prev_dir = os.path.join(WORKDIR, "pages")
    os.makedirs(prev_dir, exist_ok=True)
    code, out, _ = run([pdftoppm_bin, "-png", "-r", "100", PDF, os.path.join(prev_dir, "page")], timeout=600)
    if code == 0:
        report["previews_dir"] = prev_dir
        report["previews"] = sorted(os.listdir(prev_dir))
    else:
        report["previews_error"] = out[-300:]

out_path = save_json(os.path.join(WORKDIR, "pdf_report.json"), report)
total_chars = sum(p["chars"] for p in report["pages"])
print("PDF_INVENTORY_OK", out_path)
print("  pages=%d chars=%d figures=%d images_extracted=%d low_text_pages=%s" % (
    page_count, total_chars, len(report["figures"]), saved, report["low_text_pages"]))
if total_chars < 300:
    print("WARN: very little text - likely scanned PDF; run OCR (tesseract) on previews if available")
sys.exit(0)
