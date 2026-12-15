# -*- coding: utf-8 -*-
"""Phase 2: per-page text + figure/image inventory of the source paper PDF.

Usage: python3 02_pdf_inventory.py <paper.pdf> <WORKDIR> [--no-previews]
Writes pdf_report.json:
  - page_count, per-page char counts + 600-char text previews,
  - full_text (joined, for number cross-checking),
  - figures: images >= 150pt with page/bbox when PyMuPDF is available,
  - low_text_pages (scan candidates -> OCR),
  - extracted image files under WORKDIR/figures/,
  - page PNG previews under WORKDIR/pages/ (pdf-render tool) for visual checks.
Everything degrades gracefully: pdftotext -> pypdf -> fitz; fitz -> pypdf
(image enumeration without bbox).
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
page_count = None
try:
    from pypdf import PdfReader

    page_count = len(PdfReader(PDF).pages)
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
    report["pages"].append(page)
    if len(text.strip()) < 60:
        report["low_text_pages"].append(n)
    all_text.append(text)

report["full_text"] = "\n".join(all_text)

# ---- figure inventory -----------------------------------------------------
for p in report["pages"]:
    for i, im in enumerate(p["images"]):
        if im.get("no_bbox") or (im.get("w", 0) >= 150 and im.get("h", 0) >= 150):
            report["figures"].append({
                "page": p["n"], "img": i, "xref": im.get("xref"),
                "bbox": None if im.get("no_bbox") else [im["x"], im["y"], im["x1"], im["y1"]],
                "size_pt": [im.get("w"), im.get("h")],
            })

# ---- extract embedded images ----------------------------------------------
saved = 0
if fitz_doc is not None:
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
elif False:
    pass  # pypdf image extraction is position-less; the agent can still view page PNGs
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
