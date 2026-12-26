# -*- coding: utf-8 -*-
"""Shared helpers for the academic-deck-builder scripts.

Stdlib only. Every JSON file written by this toolkit is UTF-8 (no ASCII
escaping) so page-level evidence, source locators and Chinese text stay
readable for humans and for the verifier.
"""
import json
import os
import shutil
import subprocess
import sys
import time

INCH_EMU = 914400  # EMU per inch (PowerPoint drawing units)


def load_json(path, default=None):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default


def save_json(path, obj):
    """Atomically write JSON; returns the path written."""
    d = os.path.dirname(os.path.abspath(path))
    os.makedirs(d, exist_ok=True)
    tmp = os.path.join(d, os.path.basename(path) + ".tmp")
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)
        f.write("\n")
    os.replace(tmp, path)
    return path


def run(cmd, timeout=120, cwd=None, env=None):
    """Run a command; return (exit_code, stdout, stderr). Never raises.

    Captures bytes and decodes UTF-8 with replacement so Windows locales (GBK)
    cannot break on UTF-8 tool output (pdftotext, fc-list, soffice).
    """
    try:
        p = subprocess.run(cmd, capture_output=True, timeout=timeout, cwd=cwd, env=env)
        out = (p.stdout or b"").decode("utf-8", "replace")
        err = (p.stderr or b"").decode("utf-8", "replace")
        return p.returncode, out, err
    except FileNotFoundError:
        return 127, "", "command not found: %s" % (cmd[0] if cmd else "")
    except subprocess.TimeoutExpired:
        return 124, "", "timeout after %ds" % timeout
    except Exception as e:  # noqa: BLE001
        return 1, "", "run error: %r" % (e,)


def which(names):
    """First existing binary among *names*; None if none found."""
    if isinstance(names, str):
        names = [names]
    for n in names:
        p = shutil.which(n)
        if p:
            return p
    return None


def emu_in(v):
    """EMU -> inches, rounded to 3 decimals."""
    try:
        return round(float(v) / INCH_EMU, 3)
    except Exception:
        return None


def in_emu(v):
    """inches -> EMU."""
    return int(round(float(v) * INCH_EMU))


def pt_emu(v):
    """points -> EMU (1 pt = 12700 EMU)."""
    return int(round(float(v) * 12700))


def esc_xml(s):
    """Escape a string for XML text/attribute content."""
    return (
        str(s)
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
        .replace("'", "&apos;")
    )


def cjk_ratio(s):
    """Weighted CJK character fraction of a string (used for font size fits)."""
    if not s:
        return 0.0
    n = 0
    c = 0
    for ch in s:
        n += 1
        if "\u2e80" <= ch <= "\u9fff" or "\uf900" <= ch <= "\ufaff" or "\uff00" <= ch <= "\uffef":
            c += 1
    return c / n


def norm_number(s):
    """Normalize a numeric token for cross-file matching (strip , . spaces)."""
    return s.replace(",", "").replace(" ", "").replace("\u00a0", "")


# ---- color / theme helpers (used by 04 build and 07 lint) ------------------

def hex_to_rgb(h):
    h = (h or "").strip().lstrip("#")
    if len(h) != 6:
        return None
    try:
        return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))
    except Exception:
        return None


def rgb_to_hex(rgb):
    if not rgb:
        return None
    return "%02X%02X%02X" % (int(rgb[0]), int(rgb[1]), int(rgb[2]))


def rel_luminance(rgb):
    """WCAG 2.1 relative luminance of an sRGB triple (0-255)."""
    def _lin(c):
        c = max(0.0, min(255.0, float(c))) / 255.0
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4

    return 0.2126 * _lin(rgb[0]) + 0.7152 * _lin(rgb[1]) + 0.0722 * _lin(rgb[2])


def contrast_ratio(rgb1, rgb2):
    l1, l2 = rel_luminance(rgb1), rel_luminance(rgb2)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def _first_color(el, scheme):
    """Extract the first srgbClr/schemeClr inside an XML subtree."""
    for ch in el.iter():
        tag = ch.tag.split("}")[-1]
        if tag == "srgbClr":
            rgb = hex_to_rgb(ch.attrib.get("val"))
            if rgb:
                return rgb
        elif tag == "schemeClr":
            v = ch.attrib.get("val", "")
            alias = {"tx1": "dk1", "bg1": "lt1", "tx2": "dk2", "bg2": "lt2"}.get(v, v)
            if alias in scheme:
                rgb = hex_to_rgb(scheme[alias])
                if rgb:
                    return rgb
    return None


def read_theme_and_bg(pptx_path):
    """Read theme color scheme + master background from a PPTX package.

    Returns {"scheme": {dk1: hex,...}, "background_rgb": (r,g,b),
             "background_source": "master"|"default", "background_hex": hex}.
    Master-level solid/scheme backgrounds are resolved; picture/gradient
    backgrounds fall back to white with source "default" (07 lint records it).
    """
    import zipfile
    import xml.etree.ElementTree as ET

    scheme = {}
    bg = None
    source = "default"
    try:
        with zipfile.ZipFile(pptx_path) as z:
            names = z.namelist()
            theme = next((n for n in names if n.startswith("ppt/theme/theme") and n.endswith(".xml")), None)
            if theme:
                root = ET.fromstring(z.read(theme))
                for el in root.iter():
                    tag = el.tag.split("}")[-1]
                    if tag in ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3",
                               "accent4", "accent5", "accent6", "hlink", "folHlink"):
                        for ch in el:
                            ctag = ch.tag.split("}")[-1]
                            if ctag == "srgbClr":
                                val = (ch.attrib.get("val") or "").upper()
                                if hex_to_rgb(val):
                                    scheme[tag] = val
                            elif ctag == "sysClr":
                                val = (ch.attrib.get("lastClr") or "000000").upper()
                                if hex_to_rgb(val):
                                    scheme[tag] = val
            for mn in sorted(n for n in names if n.startswith("ppt/slideMasters/slideMaster") and n.endswith(".xml")):
                root = ET.fromstring(z.read(mn))
                for el in root.iter():
                    if el.tag.split("}")[-1] == "bg":
                        rgb = _first_color(el, scheme)
                        if rgb:
                            bg = rgb
                            source = "master"
                            break
                if bg:
                    break
    except Exception:
        pass
    if bg is None:
        bg = (255, 255, 255)
    return {"scheme": scheme, "background_rgb": bg, "background_hex": rgb_to_hex(bg),
            "background_source": source}


def timestamp():
    return time.strftime("%Y-%m-%dT%H:%M:%S%z", time.localtime())


if __name__ == "__main__":
    print("common.py: stdlib helpers, import only")
    sys.exit(0)
