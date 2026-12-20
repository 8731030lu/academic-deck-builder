# -*- coding: utf-8 -*-
"""v2 layout metrics engine: measure text with REAL font advance widths.

Replaces the v1 empirical char-width constants (CJK=1.0em, latin=0.52em) with
PIL/FreeType measurement of the resolved font files (fc-match when available,
otherwise font directories). Degrades honestly:
  - font file not found -> fallback family (recorded as font_substitution),
  - no font files at all -> empirical em widths with flag "heuristic".
CJK is measured with a CJK-capable font (notfdef box widths are rejected by
family/file hints); a non-CJK ea font falls back to a CJK measurement font and
the swap is recorded.

CLI: python3 layout_metrics.py <spec.json> <out_metrics.json> [template_report.json]
"""
import json
import os
import sys

_THIS = os.path.dirname(os.path.abspath(__file__))
if _THIS not in sys.path:
    sys.path.insert(0, _THIS)

from common import cjk_ratio, load_json, run, save_json, which  # noqa: E402

CJK_HINTS = [
    "yahei", "msyh", "simhei", "simsun", "deng", "dengxian", "noto sans sc", "notosanssc",
    "notosanscjk", "noto sans cjk", "sourcehan", "source han", "wenquanyi", "wqy",
    "pingfang", "heiti", "songti", "kaiti", "fangsong", "stsong", "stheiti", "simkai",
]
PREF_EA = ["Noto Sans CJK SC", "Noto Sans SC", "Microsoft YaHei", "SimHei", "DengXian",
           "WenQuanYi Zen Hei", "Source Han Sans SC", "SimSun"]
PREF_LATIN = ["Calibri", "Carlito", "Arial", "Liberation Sans", "DejaVu Sans", "Noto Sans"]
ALIASES = {
    "microsoftyahei": "msyh.ttc",
    "microsoftyaheibold": "msyhbd.ttc",
    "microsoftyaheiui": "msyh.ttc",
    "dengxian": "Deng.ttf",
    "simhei": "simhei.ttf",
    "simsun": "simsun.ttc",
    "nsimsun": "simsun.ttc",
    "consolas": "consola.ttf",
    "segoeui": "segoeui.ttf",
    "timesnewroman": "times.ttf",
    "couriernew": "cour.ttf",
    "calibrilight": "calibril.ttf",
}

LINE_HEIGHT = 1.20        # PowerPoint single line pitch = 1.20 * font size (measured: 18pt -> 21.6pt)
SPACE_BEFORE_RATIO = 0.20 # master bodyStyle spcBef spcPct=20000 -> 20% of line height
PARA_GAP_PT = 6.0         # space_after set by the builder on every body paragraph
INSET_X_IN = 0.10   # placeholder left+right inset each side -> 0.20in total
INSET_Y_IN = 0.05   # top+bottom each -> 0.10in total
MARL_IN = [0.375, 0.50, 0.75]  # bullet text indent per level (from standard master)


def is_cjk(ch):
    return ("\u2e80" <= ch <= "\u9fff") or ("\uf900" <= ch <= "\ufaff") or ("\uff00" <= ch <= "\uffef")


def _norm(s):
    return "".join((s or "").lower().split())


def _is_cjk_font(name):
    low = (name or "").lower()
    return any(h in low for h in CJK_HINTS)


class MetricsEngine(object):
    def __init__(self, workdir=None, env_report=None):
        self.workdir = workdir
        self.env_report = env_report or {}
        self._files = None
        self._font_cache = {}
        self._width_cache = {}
        self._resolved = {}
        self._cjk_cap_cache = {}
        self.substitutions = []
        self.cjk_fallback = None
        self.heuristic = False
        self.fc_match = which(["fc-match"])
        self.fc_list = which(["fc-list"])
        self._scan_dirs = self._font_dirs()

    # ------------------------------------------------------------------ fonts
    @staticmethod
    def _font_dirs():
        dirs = []
        windir = os.environ.get("WINDIR") or os.environ.get("SystemRoot")
        if windir:
            dirs.append(os.path.join(windir, "Fonts"))
        lad = os.environ.get("LOCALAPPDATA")
        if lad:
            dirs.append(os.path.join(lad, "Microsoft", "Windows", "Fonts"))
        dirs += ["/usr/share/fonts", "/usr/local/share/fonts", "/usr/share/fonts/truetype",
                 "/usr/share/fonts/opentype", os.path.expanduser("~/.fonts"),
                 os.path.expanduser("~/.local/share/fonts"),
                 "/System/Library/Fonts", "/Library/Fonts"]
        try:
            import matplotlib

            dirs.append(os.path.join(matplotlib.get_data_path(), "fonts", "ttf"))
        except Exception:
            pass
        return [d for d in dirs if d and os.path.isdir(d)]

    def _index(self):
        if self._files is not None:
            return self._files
        self._files = {}
        for d in self._scan_dirs:
            try:
                for root, _dirs, files in os.walk(d):
                    for fn in files:
                        if fn.lower().endswith((".ttf", ".ttc", ".otf")):
                            self._files.setdefault(fn.lower(), os.path.join(root, fn))
            except Exception:
                continue
        return self._files

    def _fc_resolve(self, family):
        if not self.fc_match or not family:
            return None
        code, out, _ = run([self.fc_match, "-f", "%{file}\n%{family}\n", family], timeout=15)
        if code != 0:
            return None
        lines = [l.strip() for l in out.splitlines() if l.strip()]
        if lines and os.path.exists(lines[0]):
            fam = lines[1] if len(lines) > 1 else family
            return {"path": lines[0], "matched_family": fam}
        return None

    def _lookup_filename(self, family):
        idx = self._index()
        f = _norm(family)
        if not f:
            return None
        alias = ALIASES.get(f)
        if alias and alias.lower() in idx:
            return idx[alias.lower()]
        cands = [f + ".ttf", f + ".ttc", f + ".otf", f + "bd.ttf", f + "bd.ttc", f + ".vf.ttf"]
        for c in cands:
            if c in idx:
                return idx[c]
        # substring match on file stems (e.g. "Noto Sans CJK SC" vs notosanscjk...)
        best = None
        for fn, path in idx.items():
            stem = _norm(os.path.splitext(fn)[0])
            if f in stem or stem in f:
                best = path
                if _is_cjk_font(path) == _is_cjk_font(family):
                    return path
        return best

    def resolve_family(self, family, kind="latin"):
        """Resolve a family name to {'path','resolved','exact','method','cjk_ok'}."""
        family = (family or "").strip()
        key = (family, kind)
        if key in self._resolved:
            return self._resolved[key]
        res = None
        if family:
            r = self._fc_resolve(family)
            if r:
                res = {"path": r["path"], "resolved": r["matched_family"], "exact": True, "method": "fc-match"}
        if res is None and family:
            p = self._lookup_filename(family)
            if p:
                res = {"path": p, "resolved": os.path.splitext(os.path.basename(p))[0], "exact": True, "method": "font-dir"}
        if res is None:
            prefs = PREF_EA if kind == "ea" else PREF_LATIN
            for cand in prefs:
                r = self._fc_resolve(cand) if self.fc_match else None
                p = (r or {}).get("path") or self._lookup_filename(cand)
                if p:
                    # fc-match always returns something; a missing CJK candidate
                    # may resolve to a Latin font, so verify capability here.
                    if kind == "ea" and not self._font_cjk_capable(p):
                        continue
                    if kind == "latin" and self._font_cjk_capable(p):
                        continue
                    res = {"path": p, "resolved": cand, "exact": False, "method": "fallback"}
                    break
            if res is None:
                # any font of the right kind
                for fn, path in sorted(self._index().items()):
                    if kind == "ea":
                        if self._font_cjk_capable(path):
                            res = {"path": path, "resolved": fn, "exact": False, "method": "fallback-any-cjk"}
                            break
                    elif not self._font_cjk_capable(path):
                        res = {"path": path, "resolved": fn, "exact": False, "method": "fallback-any"}
                        break
        if res is None:
            res = {"path": None, "resolved": None, "exact": False, "method": "none"}
        res["cjk_ok"] = self._font_cjk_capable(res["path"] or res.get("resolved") or "")
        if family and res["path"] and not res["exact"]:
            sub = {"requested": family, "used": res["resolved"], "kind": kind}
            if sub not in self.substitutions:
                self.substitutions.append(sub)
        self._resolved[key] = res
        return res

    def _font_cjk_capable(self, path_or_name):
        """CJK capability probe: filename/family hints OR glyph width probe.

        A CJK-capable font draws U+4E2D (中) at ~1.0em; Latin fallback fonts
        draw a .notdef box at 0.5-0.75em (e.g. Arial 15/20, Calibri 10/20).
        The probe catches CJK fonts whose filenames/family lack the usual hints
        (e.g. custom/wqy-like names on Linux containers).
        """
        key = path_or_name or ""
        if key in self._cjk_cap_cache:
            return self._cjk_cap_cache[key]
        ok = _is_cjk_font(key)
        if not ok and key and os.path.exists(key):
            try:
                from PIL import ImageFont

                f = ImageFont.truetype(key, 20)
                try:
                    fam, _style = f.getname()
                    if _is_cjk_font(fam or ""):
                        ok = True
                except Exception:
                    pass
                if not ok:
                    ok = float(f.getlength("\u4e2d")) >= 18.0
            except Exception:
                ok = False
        self._cjk_cap_cache[key] = bool(ok)
        return bool(ok)

    def _cjk_font_path(self):
        if self.cjk_fallback is None:
            for cand in PREF_EA:
                r = self._fc_resolve(cand) if self.fc_match else None
                p = (r or {}).get("path") or self._lookup_filename(cand)
                if p and self._font_cjk_capable(p):
                    self.cjk_fallback = p
                    break
            if self.cjk_fallback is None:
                for fn, path in sorted(self._index().items()):
                    if self._font_cjk_capable(path):
                        self.cjk_fallback = path
                        break
        return self.cjk_fallback

    def _bold_path(self, path):
        if not path or not os.path.exists(path):
            return None
        stem, ext = os.path.splitext(path)
        for suf in ("bd", "b", "bold", "Bold", "-Bold"):
            for e in (".ttf", ".ttc", ".otf"):
                cand = stem + suf + e
                if os.path.exists(cand):
                    return cand
                cand2 = stem + "-" + suf + e
                if os.path.exists(cand2):
                    return cand2
        return None

    def _load_font(self, path, size_pt, bold=False):
        if not path:
            return None, False
        p = path
        synth = False
        if bold:
            bp = self._bold_path(path)
            if bp:
                p = bp
            else:
                synth = True
        key = (p, round(float(size_pt), 2))
        if key in self._font_cache:
            return self._font_cache[key], synth
        try:
            from PIL import ImageFont

            f = ImageFont.truetype(p, int(round(size_pt)))
            self._font_cache[key] = f
            return f, synth
        except Exception:
            try:
                from PIL import ImageFont

                f = ImageFont.load_default(size=int(round(size_pt)))
                self._font_cache[key] = f
                return f, synth
            except Exception:
                return None, synth

    # ------------------------------------------------------------- measuring
    def _char_width(self, ch, size, lat_path, ea_path, bold):
        key = (ch, size, lat_path, ea_path, bold)
        if key in self._width_cache:
            return self._width_cache[key]
        if is_cjk(ch):
            path = ea_path if (ea_path and _is_cjk_font(ea_path)) else (self._cjk_font_path() or ea_path)
        else:
            path = lat_path
        font, synth = self._load_font(path, size, bold)
        w = None
        if font is not None:
            try:
                w = float(font.getlength(ch))
                if synth:
                    w *= 1.03
            except Exception:
                w = None
        if w is None:
            # heuristic fallback
            if is_cjk(ch):
                w = float(size)
            elif ch == " ":
                w = size * 0.28
            elif ch.isdigit():
                w = size * 0.55
            elif ch in ".,;:!?()[]{}<>-—_–\"'|/\\":
                w = size * 0.30
            else:
                w = size * 0.52
        self._width_cache[key] = w
        return w

    def _paths_for(self, lat, ea):
        if isinstance(lat, dict):
            lat_path = lat.get("path")
        else:
            lat_path = self.resolve_family(lat, "latin").get("path")
        if isinstance(ea, dict):
            ea_path = ea.get("path")
        else:
            ea_path = self.resolve_family(ea, "ea").get("path")
        return lat_path, ea_path

    def text_width_pt(self, text, size, lat, ea, bold=False):
        lat_path, ea_path = self._paths_for(lat, ea)
        return sum(self._char_width(ch, size, lat_path, ea_path, bold) for ch in (text or ""))

    def line_factor(self, size, lat, ea, bold=False):
        """Effective line pitch / font size.

        Calibrated against a PowerPoint COM render + PNG row profile: single
        line spacing is 1.20 * font size for both CJK and Latin runs (18pt ->
        21.6pt pitch, wrapped lines and single-line paragraphs alike). Font
        ascent/descent metrics are used only for the text-width measurement,
        not for line height.
        """
        return LINE_HEIGHT

    @staticmethod
    def _tokens(text):
        out = []
        buf = ""
        for ch in text or "":
            if is_cjk(ch):
                if buf:
                    out.append(buf)
                    buf = ""
                out.append(ch)
            elif ch == " ":
                if buf:
                    out.append(buf)
                    buf = ""
                out.append(" ")
            else:
                buf += ch
        if buf:
            out.append(buf)
        return out

    def wrap_lines(self, text, size, max_width_pt, lat, ea, bold=False):
        """Greedy wrap; CJK breaks per char, latin breaks on words."""
        if not (text or "").strip():
            return 1
        if max_width_pt <= 0:
            return 1
        lat_path, ea_path = self._paths_for(lat, ea)

        def tok_w(t):
            return sum(self._char_width(ch, size, lat_path, ea_path, bold) for ch in t)

        lines = 1
        cur = 0.0
        for tok in self._tokens(text):
            tw = tok_w(tok)
            if tok == " ":
                if cur > 0:
                    cur += tw
                continue
            if cur > 0 and cur + tw > max_width_pt:
                lines += 1
                cur = tw
            else:
                cur += tw
        return lines

    def measure_title(self, title, size, box_w_in, lat, ea, bold=True):
        max_w = max(20.0, box_w_in * 72.0 - 2 * INSET_X_IN * 72.0)
        lines = self.wrap_lines(title, size, max_w, lat, ea, bold)
        factor = self.line_factor(size, lat, ea, bold)
        height_in = (lines * size * factor) / 72.0
        return {"size": size, "lines": lines, "height_in": round(height_in, 3),
                "line_factor": round(factor, 3)}

    def measure_block(self, paragraphs, sizes, box_w_in, lat, ea):
        """Estimate the ink span of a body text block (first line top -> last line bottom).

        height = sum(lines_i * size_i * factor_i) + (n_paragraphs - 1) * PARA_GAP_PT
        (no trailing paragraph gap, no placeholder insets: this matches the
        rendered line-top span measured from the PDF).

        Between paragraphs the master body style adds spcBef = 20% of the
        paragraph line height (spcPct 20000), on top of the 6pt space_after
        that the builder writes.
        """
        lat_path, ea_path = self._paths_for(lat, ea)
        total_pt = 0.0
        details = []
        n = len(paragraphs)
        for i, p in enumerate(paragraphs):
            lvl = max(0, min(int(p.get("level", 0)), len(sizes) - 1))
            size = sizes[lvl]
            marl = MARL_IN[min(lvl, len(MARL_IN) - 1)]
            max_w = max(20.0, (box_w_in - 2 * INSET_X_IN - marl) * 72.0)
            bold = bool(p.get("bold", False))
            lines = self.wrap_lines(p.get("text", ""), size, max_w, lat, ea, bold)
            factor = self.line_factor(size, lat, ea, bold)
            h = lines * size * factor
            if i > 0:
                h += SPACE_BEFORE_RATIO * size * factor + PARA_GAP_PT
            total_pt += h
            details.append({"level": lvl, "size": size, "lines": lines, "line_factor": round(factor, 3)})
        height_in = total_pt / 72.0
        return {"height_in": round(height_in, 3), "paragraphs": details}

    def info(self):
        idx = self._index()
        return {
            "font_files_found": len(idx),
            "fc_match": bool(self.fc_match),
            "cjk_fallback_font": self._cjk_font_path(),
            "substitutions": list(self.substitutions),
        }

def measure_deck(spec, template_report=None, engine=None):
    """Measure every slide in a deck_spec; returns metrics_report dict."""
    engine = engine or MetricsEngine()
    meta = spec.get("meta", {}) or {}
    tf = (template_report or {}).get("theme_fonts", {}) or {}
    lat = meta.get("font_latin") or tf.get("minor_latin") or "Calibri"
    ea = meta.get("font_ea") or tf.get("minor_ea") or "Microsoft YaHei"
    lat_t = meta.get("font_title_latin") or tf.get("major_latin") or lat
    ea_t = meta.get("font_title_ea") or tf.get("major_ea") or ea
    w_in = float((meta.get("slide_size_in") or [13.333, 7.5])[0])
    h_in = float((meta.get("slide_size_in") or [13.333, 7.5])[1])
    body_sizes = list(meta.get("body_sizes", [18, 16, 14]))
    title_size = int(meta.get("title_size", 28))
    title_w = w_in - 1.0
    title_h = 1.0
    out = {"schema_version": "2.0", "engine": engine.info(), "slides": []}
    for s in spec.get("slides", []):
        sizes = list(s.get("body_sizes") or body_sizes)
        rec = {"id": s.get("id"), "role": s.get("role")}
        if s.get("title"):
            rec["title"] = engine.measure_title(s["title"], int(s.get("title_size") or title_size),
                                                title_w, lat_t, ea_t)
            rec["title"]["box"] = [round(title_w, 2), round(title_h, 2)]
        if s.get("bullets"):
            box_w = w_in - 1.1
            box_h = h_in - 2.25
            b = engine.measure_block(s["bullets"], sizes, box_w, lat, ea)
            b["box"] = [round(box_w, 2), round(box_h, 2)]
            rec["body"] = b
        out["slides"].append(rec)
    out["engine"] = engine.info()
    return out


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("usage: python3 layout_metrics.py <spec.json> <out_metrics.json> [template_report.json]")
        sys.exit(2)
    spec = load_json(sys.argv[1], {})
    trep = load_json(sys.argv[3], {}) if len(sys.argv) > 3 else None
    eng = MetricsEngine()
    rep = measure_deck(spec, trep, eng)
    out = save_json(sys.argv[2], rep)
    print("METRICS_OK", out)
    print("  engine:", json.dumps(rep["engine"], ensure_ascii=False))
    for s in rep["slides"]:
        t = s.get("title")
        b = s.get("body")
        print("  slide %s title=%s body=%s" % (
            s["id"], (t or {}).get("size"), (b or {}).get("height_in")))
    sys.exit(0)
