# -*- coding: utf-8 -*-
"""Phase 7 (v2): render the deck to PDF + per-page PNG and VERIFY it.

Usage:
  python3 05_render_check.py <deck.pptx> <OUTDIR> [--pdf PATH] [--workdir DIR]

v2 additions (see CHANGE_LOG.md):
  - PDF word-bbox extraction (pdftotext -bbox) -> margin/out-of-page violations
    per page (T4), with page size recorded;
  - per-page token coverage pptx text vs PDF text (T5), unmatched tokens listed;
  - image bbox bounds check when PyMuPDF is available (skipped honestly otherwise);
  - speaker-notes read-back from the pptx (notes never go to PDF by design);
  - predicted body height (build_log) vs measured PDF text height (T1 evidence);
  - violations[] consumed by 08_repair_loop.py;
  - renderers: soffice (default), external PDF via --pdf, or RENDER_HOOK
    (a local helper that renders <pptx> into <outdir>/deck.pdf).
Exit 0 = rendered (violations may exist and are listed); 2 = render unavailable/failed.
"""
import json
import os
import re
import shlex
import shutil
import sys
import xml.etree.ElementTree as ET

_THIS = os.path.dirname(os.path.abspath(__file__))
if _THIS not in sys.path:
    sys.path.insert(0, _THIS)

from common import load_json, run, save_json, which  # noqa: E402

DECK = sys.argv[1]
OUTDIR = sys.argv[2] if len(sys.argv) > 2 else "/app/output"
args = sys.argv[3:]


def _opt(name, default=None):
    if name in args:
        i = args.index(name)
        if i + 1 < len(args):
            return args[i + 1]
    return default


PDF_ARG = _opt("--pdf")
WORKDIR = _opt("--workdir") or os.environ.get("WORK_DIR", "/app/work")
NO_PREVIEWS = "--no-previews" in args
os.makedirs(OUTDIR, exist_ok=True)

# margins in points (page-size relative checks)
MARGIN_LR_PT = 0.08 * 72.0
MARGIN_T_PT = 0.05 * 72.0
MARGIN_B_PT = 0.04 * 72.0

report = {
    "schema_version": "2.0",
    "deck": DECK,
    "status": "pending",
    "render_engine": None,
    "pdf": None,
    "previews_dir": None,
    "page_count_pptx": None,
    "page_count_pdf": None,
    "page_count_match": None,
    "page_size_pt": None,
    "fonts_requested": None,
    "fonts_used": None,
    "font_substitutions": [],
    "per_page": [],
    "violations": [],
    "notes_present_pages": [],
    "issues": [],
}

# ---- slide texts / notes / count via python-pptx (preferred) ---------------
slide_texts = []
notes_len = []
slide_count = None
try:
    import pptxlib

    if pptxlib.ensure_pptx() == "python-pptx":
        d = pptxlib.open_template(DECK)
        if d is not None:
            slide_count = len(d.prs.slides)
            for s in d.prs.slides:
                texts = []
                for sh in s.shapes:
                    if sh.has_text_frame and sh.text_frame.text.strip():
                        texts.append(sh.text_frame.text)
                slide_texts.append("\n".join(texts))
                try:
                    notes_len.append(len(s.notes_slide.notes_text_frame.text) if s.has_notes_slide else 0)
                except Exception:
                    notes_len.append(0)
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
report["notes_present_pages"] = [i + 1 for i, n in enumerate(notes_len) if n > 0]

# fonts requested by the build (from build_log)
blog = load_json(os.path.join(WORKDIR, "build_log.json"), {}) or {}
report["fonts_requested"] = sorted(set((blog.get("fonts") or {}).values()))

# ---- render ---------------------------------------------------------------
pdf_path = os.path.join(OUTDIR, "deck.pdf")
if PDF_ARG and os.path.exists(PDF_ARG):
    if os.path.abspath(PDF_ARG) != os.path.abspath(pdf_path):
        shutil.copyfile(PDF_ARG, pdf_path)
    report["status"] = "rendered"
    prev = load_json(os.path.join(OUTDIR, "render_report.json"), {}) or {}
    prev_engine = prev.get("render_engine")
    if (prev_engine and prev_engine != "external_pdf"
            and os.path.abspath(prev.get("pdf") or "") == os.path.abspath(pdf_path)):
        report["render_engine"] = prev_engine  # keep the real renderer across --pdf refreshes
        report["pdf_reused_from_report"] = True
    else:
        report["render_engine"] = "external_pdf"
    report["pdf"] = pdf_path
else:
    soffice = None
    _sb = os.environ.get("SOFFICE_BIN")
    if _sb and os.path.exists(_sb):
        soffice = _sb
    if not soffice:
        soffice = which(["soffice", "libreoffice"])
    hook = os.environ.get("RENDER_HOOK")
    if soffice:
        # Isolate the LibreOffice user profile per output dir: avoids profile
        # locks when several renders run back-to-back, and keeps runs hermetic.
        try:
            from pathlib import Path
            prof = Path(os.path.join(OUTDIR, ".lo_profile")).resolve()
            prof.mkdir(parents=True, exist_ok=True)
            user_install = "-env:UserInstallation=" + prof.as_uri()
        except Exception:
            user_install = None
        cmd = [soffice, "--headless", "--norestore"]
        if user_install:
            cmd.append(user_install)
        cmd += ["--convert-to", "pdf", "--outdir", OUTDIR, DECK]
        code, out, err = run(cmd, timeout=300)
        got = os.path.exists(pdf_path)
        if not got:
            base = os.path.splitext(os.path.basename(DECK))[0] + ".pdf"
            alt = os.path.join(OUTDIR, base)
            if os.path.exists(alt) and alt != pdf_path:
                os.replace(alt, pdf_path)
                got = True
        if got:
            report["status"] = "rendered"
            report["render_engine"] = "soffice"
            report["pdf"] = pdf_path
        else:
            report["status"] = "render_failed"
            report["issues"].append("soffice exited %d: %s" % (code, (err or out)[-300:]))
    elif hook:
        import subprocess

        cmd = shlex.split(hook) if os.name != "nt" else subprocess.list2cmdline([hook])
        if os.name == "nt":
            try:
                cmd = shlex.split(hook, posix=False)
            except Exception:
                cmd = [hook]
        cmd = [c.strip('"') for c in cmd] + [DECK, OUTDIR]
        code, out, err = run(cmd, timeout=300)
        if os.path.exists(pdf_path):
            report["status"] = "rendered"
            report["render_engine"] = "hook"
            report["pdf"] = pdf_path
        else:
            report["status"] = "render_failed"
            report["issues"].append("RENDER_HOOK exited %d: %s" % (code, (err or out)[-300:]))
    else:
        report["status"] = "render_unavailable"
        report["issues"].append("no soffice/libreoffice binary found and RENDER_HOOK unset")

# ---- analysis ---------------------------------------------------------------
TOKEN_RE = re.compile(r"[A-Za-z0-9]+(?:\.[0-9]+)?")
CJK_RE = re.compile(r"[\u4e00-\u9fff]+")


def tokens_from_text(text):
    toks = set()
    for m in TOKEN_RE.finditer(text or ""):
        t = m.group(0)
        if len(t) >= 2 or t.isdigit():
            toks.add(t.lower())
    for seg in CJK_RE.findall(text or ""):
        if len(seg) == 1:
            toks.add(seg)
        else:
            for i in range(len(seg) - 1):
                toks.add(seg[i:i + 2])
    return toks


def parse_bbox_xml(xml_text):
    """Return list of pages: {'w','h','words':[(x0,y0,x1,y1,text)]}."""
    pages = []
    try:
        root = ET.fromstring(xml_text)
    except Exception:
        return pages
    # strip namespaces for simple lookup
    for el in root.iter():
        if el.tag.endswith("}page") or el.tag == "page":
            try:
                w = float(el.attrib.get("width", 0))
                h = float(el.attrib.get("height", 0))
            except Exception:
                w = h = 0.0
            words = []
            for wd in el.iter():
                if wd.tag.endswith("}word") or wd.tag == "word":
                    try:
                        words.append((float(wd.attrib["xMin"]), float(wd.attrib["yMin"]),
                                      float(wd.attrib["xMax"]), float(wd.attrib["yMax"]),
                                      (wd.text or "").strip()))
                    except Exception:
                        continue
            pages.append({"w": w, "h": h, "words": words})
    return pages


if report["pdf"]:
    pdftoppm = which(["pdftoppm"])
    if pdftoppm and not NO_PREVIEWS:
        pages_dir = os.path.join(OUTDIR, "pages")
        os.makedirs(pages_dir, exist_ok=True)
        for f in list(os.listdir(pages_dir)):
            if f.endswith(".png"):
                try:
                    os.remove(os.path.join(pages_dir, f))
                except Exception:
                    pass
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

    # ---- bbox analysis ----
    pdftotext = which(["pdftotext"])
    bbox_pages = []
    if pdftotext:
        code, out, _ = run([pdftotext, "-bbox", "-enc", "UTF-8", report["pdf"], "-"], timeout=180)
        if code == 0:
            bbox_pages = parse_bbox_xml(out)
        else:
            report["issues"].append("pdftotext -bbox failed")
    else:
        report["issues"].append("pdftotext missing - bbox overflow check skipped")

    # optional image bounds via PyMuPDF
    fitz_rects = {}
    try:
        import fitz

        doc = fitz.open(report["pdf"])
        for i in range(doc.page_count):
            rects = []
            for img in doc[i].get_images(full=True):
                for r in doc[i].get_image_rects(img[0]):
                    rects.append([round(r.x0, 1), round(r.y0, 1), round(r.x1, 1), round(r.y1, 1)])
            fitz_rects[i + 1] = rects
    except Exception:
        fitz_rects = {}

    if bbox_pages:
        report["page_size_pt"] = [round(bbox_pages[0]["w"], 2), round(bbox_pages[0]["h"], 2)]
    n_pages = len(bbox_pages) if bbox_pages else (pdf_pages or 0)
    for i in range(1, n_pages + 1):
        page = bbox_pages[i - 1] if i - 1 < len(bbox_pages) else {"w": 0, "h": 0, "words": []}
        W, H = page["w"], page["h"]
        words = page["words"]
        pviol = []
        xs0 = [w[0] for w in words]
        ys0 = [w[1] for w in words]
        xs1 = [w[2] for w in words]
        ys1 = [w[3] for w in words]
        if words and W > 0 and H > 0:
            # horizontal extent is advance-accurate; vertical bbox from pdftotext
            # uses the CJK FontBBox (inflated above/below the ink), so vertical
            # bounds use the bbox center, which tracks the ink center.
            def _bad(w, out_only=False):
                cy = 0.5 * (w[1] + w[3])
                if out_only:
                    return w[0] < 0 or w[2] > W or cy < 0 or cy > H
                return (w[0] < MARGIN_LR_PT or w[2] > W - MARGIN_LR_PT
                        or cy < MARGIN_T_PT or cy > H - MARGIN_B_PT)

            out = any(_bad(w, True) for w in words)
            bad = [w for w in words if _bad(w, out)]
            if bad:
                vtype = "text_out_of_page" if out else "text_in_margin"
                bx0 = min(w[0] for w in bad)
                by0 = min(0.5 * (w[1] + w[3]) for w in bad)
                bx1 = max(w[2] for w in bad)
                by1 = max(0.5 * (w[1] + w[3]) for w in bad)
                pviol.append({
                    "page": i, "type": vtype,
                    "detail": "word bbox crosses safe area (words=%d, centers_bbox=[%.1f,%.1f,%.1f,%.1f])"
                              % (len(bad), bx0, by0, bx1, by1),
                    "sample": [b[4] for b in bad[:5]],
                })
        # text fidelity
        joined = "".join(w[4] for w in words).lower()
        coverage = None
        unmatched = []
        if i - 1 < len(slide_texts):
            toks = tokens_from_text(slide_texts[i - 1])
            if toks:
                matched = [t for t in toks if t in joined]
                coverage = round(len(matched) / float(len(toks)), 4)
                unmatched = sorted(t for t in toks if t not in joined)[:12]
                if coverage < 0.98:
                    pviol.append({"page": i, "type": "text_missing",
                                  "detail": "token coverage %.3f < 0.98" % coverage,
                                  "sample": unmatched})
        # empty page
        if not words and not fitz_rects.get(i):
            pviol.append({"page": i, "type": "empty_page", "detail": "no words and no image rects"})
        # image bounds
        for rc in fitz_rects.get(i, []):
            if W and H and (rc[0] < -0.5 or rc[1] < -0.5 or rc[2] > W + 0.5 or rc[3] > H + 0.5):
                pviol.append({"page": i, "type": "image_out_of_page", "detail": "image rect %s" % rc})
        # heights (in) & predicted
        meas_h = round((max(ys1) - min(ys0)) / 72.0, 3) if words else 0.0
        body_words = [w for w in words if w[1] >= 1.35 * 72 and w[3] <= (H - 0.6 * 72)] if H else []
        meas_body_h = round((max(w[3] for w in body_words) - min(w[1] for w in body_words)) / 72.0, 3) if body_words else 0.0
        pred = None
        pred_span = None
        body_lines = []
        if H:
            # body-zone words: exclude bullet glyphs and the caption/footer band;
            # merge Latin/CJK tops of the same visual line (different font bboxes)
            cand = [w for w in words
                    if (w[4] not in ("\u2022", "-", "\u2013", "\u00b7", ""))
                    and w[1] >= 1.25 * 72 and w[1] <= H - 1.3 * 72]
            tops = sorted(set(round(w[1], 1) for w in cand))
            for t in tops:
                if not body_lines or t - body_lines[-1] > 16.0:
                    body_lines.append(t)
        meas_span = round((body_lines[-1] - body_lines[0]) / 72.0, 3) if len(body_lines) > 1 else 0.0
        bl = next((s for s in blog.get("slides", []) if s.get("id") == i), None)
        box_bottom_in = None
        meas_bottom_in = None
        if bl and (bl.get("fit") or {}).get("box_xywh_in") and words and H:
            # R3 split trigger: rendered body ink below the body placeholder box.
            # Ink bottom ~= word center + ~0.44*font size (ink band ~0.87em).
            bxy = bl["fit"]["box_xywh_in"]
            bx, by, bw, bh = bxy
            box_bottom_in = round(by + bh, 3)
            paras_last = (bl["fit"].get("paragraphs") or [{}])[-1]
            last_size = float(paras_last.get("size", 18) or 18)
            footer_band = H - 0.90 * 72.0
            footer_str = bl.get("footer") or ""

            def _is_footer(w):
                t = w[4]
                cy = 0.5 * (w[1] + w[3])
                if cy <= footer_band:
                    return False
                if t.isdigit() and t == str(i):
                    return True
                if t and t in footer_str:
                    return True
                return (t.startswith("来源") or t.startswith("Source")
                        or t.startswith("资料") or t.startswith("参考"))

            cand2 = []
            for w in words:
                if w[4] in ("\u2022", "-", "\u2013", "\u00b7", "") or _is_footer(w):
                    continue
                cy = 0.5 * (w[1] + w[3])
                cx = 0.5 * (w[0] + w[2])
                if cy < by * 72.0 - 8:
                    continue
                if cx < (bx - 0.12) * 72.0 or cx > (bx + bw + 0.12) * 72.0:
                    continue
                cand2.append(cy)
            if cand2:
                ink_bottom_pt = max(cand2) + 0.44 * last_size
                meas_bottom_in = round(ink_bottom_pt / 72.0, 3)
                if ink_bottom_pt > (by + bh + 0.10) * 72.0:
                    pviol.append({
                        "page": i, "type": "body_box_overflow",
                        "detail": "body ink bottom %.2fin > placeholder bottom %.2fin (est_h=%.2f vs box_h=%.2f)"
                                  % (meas_bottom_in, box_bottom_in, bl["fit"].get("est_h_in", 0), bh),
                        "sample": [],
                    })
        if bl and (bl.get("fit") or {}).get("est_h_in") is not None:
            pred = bl["fit"]["est_h_in"]
            paras = bl["fit"].get("paragraphs") or []
            if paras:
                last = paras[-1]
                pred_span = round(pred - last.get("size", 18) * last.get("line_factor", 1.22) / 72.0, 3)
        page_rec = {
            "page": i, "n_words": len(words),
            "text_bbox": [round(min(xs0), 1), round(min(ys0), 1), round(max(xs1), 1), round(max(ys1), 1)] if words else None,
            "token_coverage": coverage, "unmatched": unmatched,
            "measured_text_height_in": meas_h, "measured_body_height_in": meas_body_h,
            "measured_body_line_span_in": meas_span, "n_body_lines": len(body_lines),
            "predicted_body_est_in": pred, "predicted_body_span_in": pred_span,
            "body_box_bottom_in": box_bottom_in, "measured_body_bottom_in": meas_bottom_in,
            "notes_len": notes_len[i - 1] if i - 1 < len(notes_len) else None,
            "violations": pviol,
        }
        rr = next((p for p in report["per_page"] if p.get("page") == i), None)
        if rr is None:
            rr = {"page": i}
            report["per_page"].append(rr)
        rr.update({k: v for k, v in page_rec.items() if k != "violations"})
        rr["violations"] = len(pviol)
        report["violations"].extend(pviol)

    # previews / blank check
    if report["previews_dir"]:
        pngs = sorted(f for f in os.listdir(report["previews_dir"]) if f.endswith(".png"))
        for i, f in enumerate(pngs, start=1):
            sz = os.path.getsize(os.path.join(report["previews_dir"], f))
            rr = next((p for p in report["per_page"] if p.get("page") == i), None)
            if rr is None:
                rr = {"page": i}
                report["per_page"].append(rr)
            rr.update({"png": f, "bytes": sz, "ok": sz > 0})
        if pdf_pages and len(pngs) != pdf_pages:
            report["issues"].append("png count %d != pdf pages %d" % (len(pngs), pdf_pages))

    # text spot check
    if pdftotext:
        code, out, _ = run([pdftotext, "-layout", report["pdf"], "-"], timeout=120)
        if code == 0:
            report["pdf_text_chars"] = len(out)
            if len(out.strip()) < 40:
                report["issues"].append("rendered PDF contains almost no text")
else:
    if report["previews_dir"] is None and slide_count and not NO_PREVIEWS:
        report["issues"].append("no previews because PDF render failed/unavailable")

save_json(os.path.join(OUTDIR, "render_report.json"), report)
if report["status"] == "rendered":
    print("RENDER_OK %s (engine=%s)" % (report["pdf"], report["render_engine"]))
    print("  pages_pptx=%s pages_pdf=%s match=%s fonts_used=%s subs=%d violations=%d issues=%d" % (
        slide_count, report["page_count_pdf"], report["page_count_match"],
        (report["fonts_used"] or [])[:5], len(report["font_substitutions"]),
        len(report["violations"]), len(report["issues"])))
    for v in report["violations"][:15]:
        print("  VIOLATION p%s %s: %s" % (v["page"], v["type"], v["detail"]))
    sys.exit(0)
print("RENDER_FAIL status=%s issues=%s" % (report["status"], report["issues"]))
sys.exit(2)
