# -*- coding: utf-8 -*-
"""Uniform PPTX API for the deck scripts.

Backend selection order:
  1. python-pptx (full template inheritance),
  2. one-time `pip install python-pptx` (fast-fail: --timeout 10 --retries 0,
     overall <=35 s by default; override PPTX_PIP_TIMEOUT, skip with PPTX_NO_PIP=1),
  3. pptx_min (stdlib-only minimal builder; no template inheritance, no notes).

Both backends expose the same Deck/Slide facade so deck_build logic stays
single-sourced. The chosen backend is recorded in build_log and result.json.
"""
import os
import sys

_THIS = os.path.dirname(os.path.abspath(__file__))
if _THIS not in sys.path:
    sys.path.insert(0, _THIS)

from common import emu_in  # noqa: E402

_BACKEND = None


def normalize_zip(path):
    """Rewrite an OOXML package with fixed zip entry timestamps.

    python-pptx writes zip entries with the current wall-clock time, so two
    builds from identical input differ only in zip metadata. Rewriting with a
    constant timestamp makes repeated builds byte-identical (idempotent).
    """
    import zipfile

    if not path or not os.path.exists(path):
        return False
    tmp = path + ".norm"
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            zi = zipfile.ZipInfo(item.filename, date_time=(1980, 1, 1, 0, 0, 0))
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = item.external_attr
            zout.writestr(zi, data)
    os.replace(tmp, path)
    return True


def _cache_dir():
    return os.environ.get("WORK_DIR", "/app/work")


def ensure_pptx():
    """Pick a backend; returns 'python-pptx' or 'min'. Caches the decision."""
    global _BACKEND
    if _BACKEND:
        return _BACKEND
    if os.environ.get("FORCE_PPTX_MIN") == "1":
        _BACKEND = "min"
        return _BACKEND
    try:
        import pptx  # noqa: F401

        _BACKEND = "python-pptx"
        return _BACKEND
    except ImportError:
        pass
    cache = os.path.join(_cache_dir(), "pptx_backend.txt")
    if os.path.exists(cache):
        try:
            with open(cache, "r", encoding="utf-8") as f:
                _BACKEND = f.read().strip() or "min"
            if _BACKEND == "python-pptx":
                import pptx  # noqa: F401
            return _BACKEND
        except Exception:
            pass
    code = 1
    if os.environ.get("PPTX_NO_PIP") != "1":
        try:
            import subprocess

            timeout_s = 35
            try:
                timeout_s = max(5, int(os.environ.get("PPTX_PIP_TIMEOUT", "35")))
            except Exception:
                pass
            p = subprocess.run(
                [sys.executable, "-m", "pip", "install", "--quiet", "--disable-pip-version-check",
                 "--timeout", "10", "--retries", "0", "python-pptx"],
                capture_output=True,
                text=True,
                timeout=timeout_s,
            )
            code = p.returncode
        except Exception:
            code = 1
    if code == 0:
        try:
            import pptx  # noqa: F401

            _BACKEND = "python-pptx"
        except ImportError:
            _BACKEND = "min"
    else:
        _BACKEND = "min"
    try:
        os.makedirs(_cache_dir(), exist_ok=True)
        with open(cache, "w", encoding="utf-8") as f:
            f.write(_BACKEND)
    except Exception:
        pass
    return _BACKEND


def ph_kind(ph):
    """Normalize a placeholder to kind: title/subtitle/body/picture/date/footer/slide_number/other."""
    try:
        t = str(ph.placeholder_format.type).upper()
        idx = ph.placeholder_format.idx
    except Exception:
        return "other"
    if "SUBTITLE" in t:
        return "subtitle"
    if "CENTER_TITLE" in t or "TITLE" in t:
        return "title"
    if "PICTURE" in t or "CLIP_ART" in t or "MEDIA" in t:
        return "picture"
    if "DATE" in t:
        return "date"
    if "FOOTER" in t:
        return "footer"
    if "SLIDE_NUMBER" in t or "SLIDE_NUM" in t:
        return "slide_number"
    if "BODY" in t or "OBJECT" in t or "CONTENT" in t or "TEXT" in t or "CHART" in t or "TABLE" in t:
        return "body"
    if idx == 0:
        return "title"
    if idx == 1:
        return "body"
    return "other"


def open_template(path):
    """Return a Deck for *path*, or None when the backend cannot parse templates."""
    backend = ensure_pptx()
    if backend == "python-pptx":
        from pptx import Presentation

        return PptxDeck(Presentation(path))
    return None


def new_fallback(w_in=13.333, h_in=7.5):
    """Fallback deck (pptx_min backend)."""
    from pptx_min import MinDeck

    return MinDeckFacade(MinDeck(w_in, h_in))


# --------------------------------------------------------------------------
# python-pptx backend
# --------------------------------------------------------------------------
class PptxDeck(object):
    backend = "python-pptx"
    inheritance = True

    def __init__(self, prs):
        self.prs = prs
        self.w_in = round(prs.slide_width / 914400.0, 3)
        self.h_in = round(prs.slide_height / 914400.0, 3)
        self.layouts = []
        for i, lay in enumerate(prs.slide_layouts):
            phs = []
            for ph in lay.placeholders:
                try:
                    x, y = emu_in(ph.left), emu_in(ph.top)
                    w, h = emu_in(ph.width), emu_in(ph.height)
                except Exception:
                    x = y = w = h = None
                try:
                    prompt = ph.text_frame.text
                except Exception:
                    prompt = ""
                vert = False
                try:
                    from pptx.oxml.ns import qn as _qn

                    txbody = ph._element.find(_qn("p:txBody"))
                    if txbody is not None:
                        bodyPr = txbody.find(_qn("a:bodyPr"))
                        if bodyPr is not None and bodyPr.get("vert") in ("eaVert", "vert", "vert270"):
                            vert = True
                except Exception:
                    pass
                phs.append({
                    "idx": ph.placeholder_format.idx,
                    "type": ph_kind(ph),
                    "name": ph.name or "",
                    "x": x, "y": y, "w": w, "h": h,
                    "prompt": prompt,
                    "vert": vert,
                })
            self.layouts.append({
                "idx": i,
                "name": lay.name or ("Layout %d" % (i + 1)),
                "placeholders": phs,
            })
        self.masters = [{"index": i, "layouts": len(m.slide_layouts)} for i, m in enumerate(prs.slide_masters)]
        self.theme_fonts = self._theme_fonts()
        self.colors = self._theme_colors()

    def _theme_xml_root(self):
        try:
            from pptx.opc.constants import RELATIONSHIP_TYPE as RT
            from lxml import etree

            master = self.prs.slide_masters[0]
            theme_part = master.part.part_related_by(RT.THEME)
            return etree.fromstring(theme_part.blob)
        except Exception:
            return None

    def _theme_fonts(self):
        out = {"major_latin": None, "minor_latin": None, "major_ea": None, "minor_ea": None}
        root = self._theme_xml_root()
        if root is None:
            return out
        A = "http://schemas.openxmlformats.org/drawingml/2006/main"
        for role in ("major", "minor"):
            for script in ("latin", "ea"):
                els = root.findall(".//{%s}%sFont/{%s}%s" % (A, role, A, script))
                if els:
                    out["%s_%s" % (role, script)] = els[0].get("typeface")
        return out

    def _theme_colors(self):
        out = {}
        root = self._theme_xml_root()
        if root is None:
            return out
        A = "http://schemas.openxmlformats.org/drawingml/2006/main"
        for name in ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3",
                     "accent4", "accent5", "accent6", "hlink", "folHlink"]:
            els = root.findall(".//{%s}clrScheme/{%s}%s" % (A, A, name))
            if not els:
                continue
            c = els[0][0]
            if c.tag.endswith("sysClr"):
                val = c.get("lastClr")
            else:
                val = c.get("val")
            if val:
                out[name] = val.upper()
        return out

    def slides_info(self):
        info = []
        for n, s in enumerate(self.prs.slides, start=1):
            shapes = []
            for sh in s.shapes:
                text = ""
                if sh.has_text_frame:
                    text = sh.text_frame.text[:120].replace("\n", " / ")
                shapes.append({
                    "type": str(sh.shape_type),
                    "name": sh.name or "",
                    "text": text,
                    "is_picture": str(sh.shape_type).find("PICTURE") >= 0,
                })
            info.append({
                "n": n,
                "layout": s.slide_layout.name if s.slide_layout is not None else None,
                "shapes": shapes,
            })
        return info

    def clear_slides(self):
        """Remove all pre-existing slides (template sample pages) and their parts."""
        from pptx.oxml.ns import qn

        prs = self.prs
        xml_slides = prs.slides._sldIdLst
        removed = 0
        for sld_id in list(xml_slides):
            r_id = sld_id.get(qn("r:id"))
            if r_id:
                try:
                    prs.part.drop_rel(r_id)
                except Exception:
                    pass
            xml_slides.remove(sld_id)
            removed += 1
        return removed

    def add_slide(self, layout_idx):
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[layout_idx])
        return PptxSlide(self, slide, layout_idx)

    def save(self, path):
        d = os.path.dirname(os.path.abspath(path))
        os.makedirs(d, exist_ok=True)
        self.prs.save(path)
        return path


class PptxSlide(object):
    def __init__(self, deck, slide, layout_idx):
        self.deck = deck
        self._slide = slide
        self.layout_idx = layout_idx

    def layout_name(self):
        lay = self._slide.slide_layout
        return lay.name if lay is not None else None

    def master_name(self):
        try:
            return self._slide.slide_layout.slide_master.name or "Master"
        except Exception:
            return "Master"

    def ph(self, kind):
        for ph in self._slide.placeholders:
            if ph_kind(ph) == kind:
                return ph
        return None

    def remove_ph(self, kind):
        ph = self.ph(kind)
        if ph is not None:
            sp = ph._element
            sp.getparent().remove(sp)
            return True
        return False

    def remove_phs(self, kind, keep=None):
        """Remove every placeholder of *kind* except *keep* (a ph shape)."""
        removed = []
        for ph in list(self._slide.placeholders):
            if ph_kind(ph) != kind:
                continue
            same = False
            if keep is not None:
                try:
                    same = ph._element is keep._element
                except Exception:
                    same = ph is keep
            if same:
                continue
            sp = ph._element
            sp.getparent().remove(sp)
            try:
                removed.append(ph.placeholder_format.idx)
            except Exception:
                removed.append(-1)
        return removed

    def set_footer(self, text):
        ph = self.ph("footer")
        if ph is None or not ph.has_text_frame:
            return None
        from pptx.util import Pt

        tf = ph.text_frame
        tf.clear()
        run = tf.paragraphs[0].add_run()
        run.text = text
        run.font.size = Pt(9)
        return ph

    def set_page_number(self, text):
        ph = self.ph("slide_number")
        if ph is None or not ph.has_text_frame:
            return None
        tf = ph.text_frame
        tf.clear()
        run = tf.paragraphs[0].add_run()
        run.text = text
        return ph

    def resize_ph(self, kind, w_in=None, h_in=None):
        ph = self.ph(kind)
        if ph is None:
            return None
        from pptx.util import Inches

        if w_in is not None:
            ph.width = Inches(w_in)
        if h_in is not None:
            ph.height = Inches(h_in)
        return ph

    @staticmethod
    def _style_run(run, text, size_pt, bold, color_hex, latin, ea):
        from pptx.util import Pt
        from pptx.dml.color import RGBColor
        from pptx.oxml.ns import qn

        run.text = text
        run.font.size = Pt(size_pt)
        run.font.bold = bool(bold)
        run.font.color.rgb = RGBColor.from_string(color_hex)
        if latin:
            run.font.name = latin
        if ea:
            rPr = run._r.get_or_add_rPr()
            ea_el = rPr.find(qn("a:ea"))
            if ea_el is None:
                ea_el = rPr.makeelement(qn("a:ea"), {})
                latin_el = rPr.find(qn("a:latin"))
                if latin_el is not None:
                    latin_el.addnext(ea_el)
                else:
                    rPr.append(ea_el)
            ea_el.set("typeface", ea)
        return run

    def set_title(self, text, size_pt=28, bold=True, color="1F1F1F", latin=None, ea=None):
        ph = self.ph("title")
        if ph is None:
            return None
        tf = ph.text_frame
        tf.clear()
        p = tf.paragraphs[0]
        self._style_run(p.add_run(), text, size_pt, bold, color,
                        latin or self.deck.theme_fonts.get("major_latin") or "Calibri",
                        ea or self.deck.theme_fonts.get("major_ea") or "Noto Sans CJK SC")
        return ph

    def set_subtitle(self, text, size_pt=18, color="404040", latin=None, ea=None):
        ph = self.ph("subtitle")
        if ph is None:
            return None
        tf = ph.text_frame
        tf.clear()
        p = tf.paragraphs[0]
        self._style_run(p.add_run(), text, size_pt, False, color,
                        latin or self.deck.theme_fonts.get("minor_latin") or "Calibri",
                        ea or self.deck.theme_fonts.get("minor_ea") or "Noto Sans CJK SC")
        return ph

    def set_body(self, paragraphs, sizes=(18, 16, 14), color="1F1F1F", latin=None, ea=None):
        """paragraphs: [{text, level, bold}] -> fills the first body placeholder."""
        ph = self.ph("body")
        if ph is None:
            return None
        from pptx.util import Pt

        tf = ph.text_frame
        tf.clear()
        latin = latin or self.deck.theme_fonts.get("minor_latin") or "Calibri"
        ea = ea or self.deck.theme_fonts.get("minor_ea") or "Noto Sans CJK SC"
        for i, para in enumerate(paragraphs):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.level = max(0, min(int(para.get("level", 0)), len(sizes) - 1))
            p.space_after = Pt(6)
            self._style_run(p.add_run(), para.get("text", ""),
                            sizes[p.level], para.get("bold", False), color, latin, ea)
        return ph

    def add_textbox(self, x, y, w, h, paragraphs, size_pt=14, color="1F1F1F",
                    latin=None, ea=None, name="TextBox", align=None, bullet=True):
        from pptx.util import Inches, Pt

        tb = self._slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tb.name = name
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = 0
        tf.margin_right = 0
        tf.margin_top = 0
        tf.margin_bottom = 0
        latin = latin or self.deck.theme_fonts.get("minor_latin") or "Calibri"
        ea = ea or self.deck.theme_fonts.get("minor_ea") or "Noto Sans CJK SC"
        for i, para in enumerate(paragraphs):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.level = max(0, min(int(para.get("level", 0)), 2))
            p.space_after = Pt(6)
            if align:
                from pptx.enum.text import PP_ALIGN

                p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}.get(align, PP_ALIGN.LEFT)
            text = para.get("text", "")
            if bullet and para.get("bullet", True) and text:
                text = ("\u2022 " if para.get("level", 0) == 0 else "\u2013 ") + text
            self._style_run(p.add_run(), text, size_pt, para.get("bold", False), color, latin, ea)
        return tb

    def add_picture(self, path, x, y, w, h, fit="contain"):
        from pptx.util import Inches

        from pptx_min import image_size

        info = image_size(path)
        if info is None:
            raise ValueError("cannot determine image size for %s" % path)
        iw, ih, _ext = info
        ai = float(iw) / float(ih)
        ac = float(w) / float(h)
        if fit == "cover":
            # v2: real crop to the container aspect (no overflow, no distortion)
            pic = self._slide.shapes.add_picture(path, Inches(x), Inches(y), Inches(w), Inches(h))
            if ai > ac:
                c = (1.0 - ac / ai) / 2.0
                pic.crop_left = c
                pic.crop_right = c
                crop = {"left": round(c, 4), "right": round(c, 4), "top": 0.0, "bottom": 0.0}
            else:
                c = (1.0 - ai / ac) / 2.0
                pic.crop_top = c
                pic.crop_bottom = c
                crop = {"left": 0.0, "right": 0.0, "top": round(c, 4), "bottom": round(c, 4)}
            return {"x": round(x, 3), "y": round(y, 3), "w": round(w, 3), "h": round(h, 3),
                    "scale": round(max(w / iw, h / ih), 4), "fit": "cover", "crop": crop,
                    "aspect_ratio_error": 0.0, "src_w": iw, "src_h": ih}
        scale = min(w / iw, h / ih)
        dw, dh = iw * scale, ih * scale
        dx, dy = x + (w - dw) / 2.0, y + (h - dh) / 2.0
        self._slide.shapes.add_picture(path, Inches(dx), Inches(dy), Inches(dw), Inches(dh))
        err = abs((dw / dh) / ai - 1.0) if dh else 0.0
        return {"x": round(dx, 3), "y": round(dy, 3), "w": round(dw, 3), "h": round(dh, 3),
                "scale": round(scale, 4), "fit": "contain", "crop": None,
                "aspect_ratio_error": round(err, 5), "src_w": iw, "src_h": ih}

    def add_table(self, headers, rows, x, y, w, h, size_pt=12, color="1F1F1F",
                  accent="4472C4", bg="FFFFFF", latin=None, ea=None, col_widths=None,
                  merges=None, align=None, font_size=None):
        """Add an editable native table; supports multi-row headers and merges.

        headers: [h1, h2] (one header row) or [[h1, h2], [h3, h4]] (multi-row).
        merges: [{r1, c1, r2, c2}, ...] 0-based over header+body rows.
        align: "l"|"c"|"r" or per-column list.
        """
        from pptx.util import Inches
        from pptx.dml.color import RGBColor
        from pptx.enum.text import PP_ALIGN

        if headers and isinstance(headers[0], (list, tuple)):
            hrows = [[str(c) for c in r] for r in headers]
        elif headers:
            hrows = [[str(c) for c in headers]]
        else:
            hrows = []
        rows = [[str(c) for c in r] for r in (rows or [])]
        all_rows = hrows + rows
        ncols = max([len(r) for r in all_rows] + [1])
        nrows = len(all_rows)
        shape = self._slide.shapes.add_table(nrows, ncols, Inches(x), Inches(y),
                                             Inches(w), Inches(h))
        table = shape.table
        if isinstance(col_widths, (list, tuple)) and len(col_widths) == ncols:
            total = float(sum(float(v) for v in col_widths if float(v) > 0) or 1.0)
            for j, cwv in enumerate(col_widths):
                try:
                    table.columns[j].width = Inches(w * max(0.05, float(cwv)) / total)
                except Exception:
                    pass
        # normalize merges (clamp; skip invalid/single-cell)
        covered = set()
        merge_list = []
        for mg in merges or []:
            if not isinstance(mg, dict):
                continue
            try:
                r1 = max(0, min(nrows - 1, int(mg.get("r1", 0))))
                c1 = max(0, min(ncols - 1, int(mg.get("c1", 0))))
                r2 = max(0, min(nrows - 1, int(mg.get("r2", r1))))
                c2 = max(0, min(ncols - 1, int(mg.get("c2", c1))))
            except Exception:
                continue
            if r1 > r2:
                r1, r2 = r2, r1
            if c1 > c2:
                c1, c2 = c2, c1
            if r1 == r2 and c1 == c2:
                continue
            if any((r, c) in covered for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)):
                continue
            merge_list.append((r1, c1, r2, c2))
            for r in range(r1, r2 + 1):
                for c in range(c1, c2 + 1):
                    if (r, c) != (r1, c1):
                        covered.add((r, c))
        for r1, c1, r2, c2 in merge_list:
            try:
                table.cell(r1, c1).merge(table.cell(r2, c2))
            except Exception:
                pass
        accent_hex = (accent or "4472C4").upper()
        try:
            ar, ag, ab = int(accent_hex[0:2], 16), int(accent_hex[2:4], 16), int(accent_hex[4:6], 16)
            lum = (0.2126 * ar + 0.7152 * ag + 0.0722 * ab) / 255.0
        except Exception:
            lum = 0.5
        head_font = "FFFFFF" if lum < 0.55 else "1F1F1F"
        n_head = len(hrows)
        head_h = min(0.34, max(0.24, 0.30 * h / max(1.0, nrows)))
        body_h = min(0.42, max(0.20, (float(h) - head_h * n_head) / max(1, len(rows))))
        for r in range(nrows):
            try:
                table.rows[r].height = Inches(head_h if r < n_head else body_h)
            except Exception:
                pass
        use_size = int(font_size or size_pt)
        if isinstance(align, str):
            aligns = [align] * ncols
        elif isinstance(align, (list, tuple)):
            aligns = [str(a) for a in align] + ["l"] * ncols
        else:
            aligns = ["c" if r < 0 else "l" for r in range(ncols)]
        amap = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT,
                "left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
        for i in range(nrows):
            vals = all_rows[i]
            for j in range(ncols):
                if (i, j) in covered:
                    continue
                text = vals[j] if j < len(vals) else ""
                cell = table.cell(i, j)
                cell.margin_left = Inches(0.05)
                cell.margin_right = Inches(0.05)
                cell.margin_top = Inches(0.02)
                cell.margin_bottom = Inches(0.02)
                cell.vertical_anchor = 3  # middle
                cell.fill.solid()
                if i < n_head:
                    cell.fill.fore_color.rgb = RGBColor.from_string(accent_hex if len(accent_hex) == 6 else "4472C4")
                else:
                    cell.fill.fore_color.rgb = RGBColor.from_string((bg or "FFFFFF").upper())
                tf = cell.text_frame
                tf.word_wrap = True
                p = tf.paragraphs[0]
                if i >= n_head:
                    try:
                        p.alignment = amap.get(aligns[j].lower(), PP_ALIGN.LEFT)
                    except Exception:
                        pass
                r = p.runs[0] if p.runs else p.add_run()
                self._style_run(r, text, use_size, i < n_head,
                                head_font if i < n_head else (color or "1F1F1F"), latin, ea)
        return {"rows": len(rows), "header_rows": n_head, "cols": ncols,
                "merges": len(merge_list), "x": round(x, 3), "y": round(y, 3),
                "w": round(w, 3), "h": round(h, 3), "size_pt": use_size}

    def set_notes(self, text):
        try:
            self._slide.notes_slide.notes_text_frame.text = text
            return True
        except Exception:
            return False


# --------------------------------------------------------------------------
# pptx_min backend facade
# --------------------------------------------------------------------------
class MinDeckFacade(object):
    backend = "pptx_min"
    inheritance = False

    def __init__(self, deck):
        self.deck = deck
        self.w_in = deck.w_in
        self.h_in = deck.h_in
        self.layouts = [dict(d) for d in deck.layouts]
        self.masters = [{"index": 0, "layouts": 1}]
        self.theme_fonts = dict(deck.theme_fonts)
        self.colors = dict(deck.colors)

    def slides_info(self):
        return []

    def clear_slides(self):
        return 0

    def add_slide(self, layout_idx):
        return MinSlideFacade(self, self.deck.add_slide(layout_idx), layout_idx)

    def save(self, path):
        return self.deck.save(path)


class MinSlideFacade(object):
    def __init__(self, deck, slide, layout_idx):
        self.deck = deck
        self._slide = slide
        self.layout_idx = layout_idx

    def layout_name(self):
        return self.deck.layouts[self.layout_idx]["name"]

    def master_name(self):
        return "Master (pptx_min)"

    def ph(self, kind):
        return None

    def remove_ph(self, kind):
        return False

    def set_title(self, text, size_pt=28, bold=True, color="1F1F1F", latin=None, ea=None):
        self._slide.title_box([text], size_pt=size_pt, bold=bold, color=color)
        self._slide.latin_used = latin
        return "textbox"

    def set_subtitle(self, text, size_pt=18, color="404040", latin=None, ea=None):
        from common import in_emu

        w = self.deck.w_in
        self._slide.text_box(
            [{"runs": [{"text": text, "bold": False}], "level": 0, "bullet": False, "align": "l"}],
            size_pt, color, x=in_emu(0.5), y=in_emu(1.6), w=in_emu(w - 1.0), h=in_emu(0.6),
        )
        return "textbox"

    def set_body(self, paragraphs, sizes=(18, 16, 14), color="1F1F1F", latin=None, ea=None):
        paras = [{"runs": [{"text": p.get("text", ""), "bold": p.get("bold", False)}],
                  "level": p.get("level", 0), "bullet": True, "align": "l"} for p in paragraphs]
        self._slide.body_box(paras, size_pt=sizes[0], color=color)
        return "textbox"

    def add_textbox(self, x, y, w, h, paragraphs, size_pt=14, color="1F1F1F",
                    latin=None, ea=None, name="TextBox", align=None, bullet=True):
        from common import in_emu

        paras = []
        for p in paragraphs:
            text = p.get("text", "")
            if bullet and p.get("bullet", True) and text:
                text = ("\u2022 " if p.get("level", 0) == 0 else "\u2013 ") + text
            paras.append({"runs": [{"text": text, "bold": p.get("bold", False)}],
                          "level": p.get("level", 0), "bullet": False, "align": align or "l"})
        self._slide.text_box(paras, size_pt, color, in_emu(x), in_emu(y), in_emu(w), in_emu(h), name=name)
        return "textbox"

    def add_picture(self, path, x, y, w, h, fit="contain"):
        from common import in_emu

        applied = "contain" if fit == "cover" else fit
        res = self._slide.picture(path, in_emu(x), in_emu(y), in_emu(w), in_emu(h), fit=applied)
        return {"x": round(res["x"] / 914400.0, 3), "y": round(res["y"] / 914400.0, 3),
                "w": round(res["w"] / 914400.0, 3), "h": round(res["h"] / 914400.0, 3),
                "scale": round(res["scale"], 4), "fit": res.get("fit", applied),
                "crop": None, "aspect_ratio_error": 0.0,
                "cover_unsupported": fit == "cover"}

    def remove_phs(self, kind, keep=None):
        return []

    def set_footer(self, text):
        return None

    def set_page_number(self, text):
        return None

    def resize_ph(self, kind, w_in=None, h_in=None):
        return None

    def add_table(self, headers, rows, x, y, w, h, size_pt=12, color="1F1F1F",
                  accent="4472C4", bg="FFFFFF", latin=None, ea=None, col_widths=None,
                  merges=None, align=None, font_size=None):
        hlines = []
        if headers and isinstance(headers[0], (list, tuple)):
            hlines = [" | ".join(str(v) for v in r) for r in headers]
        elif headers:
            hlines = [" | ".join(str(v) for v in headers)]
        lines = hlines + [" | ".join(str(c) for c in r) for r in (rows or [])]
        paras = [{"text": ln, "level": 0, "bullet": False, "bold": i < max(1, len(hlines))}
                 for i, ln in enumerate(lines)]
        self.add_textbox(x, y, w, h, paras, size_pt=int(font_size or size_pt), color=color,
                         latin=latin, ea=ea, name="TableText", align="l", bullet=False)
        return {"rows": len(rows or []), "header_rows": max(1, len(hlines)),
                "cols": len(headers or []), "merges": 0,
                "x": round(x, 3), "y": round(y, 3), "w": round(w, 3), "h": round(h, 3),
                "size_pt": int(font_size or size_pt), "simplified": True}

    def set_notes(self, text):
        self._slide.set_notes(text)
        return False  # notes are not persisted by pptx_min (documented limit)


if __name__ == "__main__":
    print("pptxlib.py backend:", ensure_pptx())
    sys.exit(0)
