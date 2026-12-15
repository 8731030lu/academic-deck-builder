# -*- coding: utf-8 -*-
"""Phase 7: render the deck to PDF + per-page PNG and verify consistency.

Usage: python3 05_render_check.py <deck.pptx> <OUTDIR>
Pipeline: soffice/libreoffice headless -> PDF; pdftoppm -> page PNGs;
pdffonts -> font substitution check; pypdf -> page count comparison.
Writes OUTDIR/render_report.json. Exit code 0 = rendered; 2 = failed.

If no office renderer exists, the report says so honestly: deliver the pptx,
mark render as unavailable, and never fabricate previews.
"""
import json
import os
import re
import sys

_THIS = os.path.dirname(os.path.abspath(__file__))
if _THIS not in sys.path:
    sys.path.insert(0, _THIS)

from common import load_json, run, save_json, which  # noqa: E402

DECK = sys.argv[1]
OUTDIR = sys.argv[2] if len(sys.argv) > 2 else "/app/output"
WORKDIR = os.environ.get("WORK_DIR", "/app/work")
os.makedirs(OUTDIR, exist_ok=True)

report = {
    "deck": DECK,
    "status": "pending",
    "pdf": None,
    "previews_dir": None,
    "page_count_pptx": None,
    "page_count_pdf": None,
    "page_count_match": None,
    "fonts_requested": None,
    "fonts_used": None,
    "font_substitutions": [],
    "per_page": [],
    "issues": [],
}

# fonts requested by the build (from build_log)
blog = load_json(os.path.join(WORKDIR, "build_log.json"), {})
report["fonts_requested"] = sorted(set(blog.get("fonts", {}).values()))

# pptx slide count (python-pptx preferred, zip-listing fallback)
slide_count = None
try:
    import pptxlib

    if pptxlib.ensure_pptx() == "python-pptx":
        d = pptxlib.open_template(DECK)
        if d is not None:
            slide_count = len(d.prs.slides)
except Exception:
    pass
if slide_count is None:
    try:
        import zipfile

        with zipfile.ZipFile(DECK, "r") as z:
            slide_count = sum(1 for n in z.namelist() if re.match(r"^ppt/slides/slide\d+\.xml$", n))
    except Exception:
        pass
report["page_count_pptx"] = slide_count

# ---- render ---------------------------------------------------------------
soffice = which(["soffice", "libreoffice"])
pdf_path = os.path.join(OUTDIR, "deck.pdf")
if soffice:
    code, out, err = run([soffice, "--headless", "--norestore", "--convert-to", "pdf",
                          "--outdir", OUTDIR, DECK], timeout=300)
    got = os.path.exists(pdf_path)
    if not got:
        # LibreOffice names the output after the source base name
        base = os.path.splitext(os.path.basename(DECK))[0] + ".pdf"
        alt = os.path.join(OUTDIR, base)
        if os.path.exists(alt) and alt != pdf_path:
            os.replace(alt, pdf_path)
            got = True
    if got:
        report["status"] = "rendered"
        report["pdf"] = pdf_path
        report["render_cmd"] = soffice
    else:
        report["status"] = "render_failed"
        report["issues"].append("soffice exited %d: %s" % (code, (err or out)[-300:]))
else:
    report["status"] = "render_unavailable"
    report["issues"].append("no soffice/libreoffice binary found")

if report["pdf"]:
    pdftoppm = which(["pdftoppm"])
    if pdftoppm:
        pages_dir = os.path.join(OUTDIR, "pages")
        os.makedirs(pages_dir, exist_ok=True)
        code, out, err = run([pdftoppm, "-png", "-r", "110", report["pdf"],
                              os.path.join(pages_dir, "page")], timeout=600)
        if code == 0:
            report["previews_dir"] = pages_dir
        else:
            report["issues"].append("pdftoppm failed: %s" % err[-200:])

    pdffonts = which(["pdffonts"])
    if pdffonts:
        code, out, _ = run([pdffonts, report["pdf"]], timeout=120)
        if code == 0:
            fonts_used = []
            for line in out.splitlines()[2:]:
                parts = line.split()
                if len(parts) >= 2:
                    fonts_used.append(parts[0])
            report["fonts_used"] = sorted(set(fonts_used))
            if report["fonts_requested"]:
                for req in report["fonts_requested"]:
                    hit = any(req.lower() in f.lower() or f.lower().startswith(req.lower().split(" ")[0])
                              for f in report["fonts_used"])
                    if not hit:
                        report["font_substitutions"].append(
                            {"requested": req, "used_candidates": report["fonts_used"]})
    else:
        report["issues"].append("pdffonts missing - font substitution check skipped")

    # page counts
    pdf_pages = None
    try:
        from pypdf import PdfReader

        pdf_pages = len(PdfReader(report["pdf"]).pages)
    except Exception:
        pass
    report["page_count_pdf"] = pdf_pages
    if slide_count is not None and pdf_pages is not None:
        report["page_count_match"] = (slide_count == pdf_pages)
        if not report["page_count_match"]:
            report["issues"].append("page count mismatch: pptx=%s pdf=%s" % (slide_count, pdf_pages))

    # per-page previews + blank-page check
    if report["previews_dir"]:
        pngs = sorted(f for f in os.listdir(report["previews_dir"]) if f.endswith(".png"))
        for i, f in enumerate(pngs, start=1):
            sz = os.path.getsize(os.path.join(report["previews_dir"], f))
            report["per_page"].append({"page": i, "png": f, "bytes": sz, "ok": sz > 0})
        if pdf_pages and len(pngs) != pdf_pages:
            report["issues"].append("png count %d != pdf pages %d" % (len(pngs), pdf_pages))

    # text spot check
    pdftotext = which(["pdftotext"])
    if pdftotext:
        code, out, _ = run([pdftotext, "-layout", report["pdf"], "-"], timeout=120)
        if code == 0:
            report["pdf_text_chars"] = len(out)
            if len(out.strip()) < 40:
                report["issues"].append("rendered PDF contains almost no text")
else:
    if report["previews_dir"] is None and slide_count:
        report["issues"].append("no previews because PDF render failed/unavailable")

save_json(os.path.join(OUTDIR, "render_report.json"), report)
if report["status"] == "rendered":
    print("RENDER_OK %s" % report["pdf"])
    print("  pages_pptx=%s pages_pdf=%s match=%s fonts_used=%s substitutions=%d issues=%d" % (
        slide_count, report["page_count_pdf"], report["page_count_match"],
        (report["fonts_used"] or [])[:6], len(report["font_substitutions"]), len(report["issues"])))
    sys.exit(0)
print("RENDER_FAIL status=%s issues=%s" % (report["status"], report["issues"]))
sys.exit(2)
