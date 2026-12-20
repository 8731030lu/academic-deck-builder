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
for p in report["pages"]:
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
        if include:
            report["figures"].append({
                "page": p["n"], "img": i, "xref": im.get("xref"),
                "bbox": bbox, "size_pt": size_pt,
                "px": im.get("px") or [im.get("w"), im.get("h")],
                "file": im.get("file"),
                "source": im.get("source", "pymupdf"),
                "bbox_source": im.get("bbox_source", "pymupdf" if bbox else None),
            })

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
