# -*- coding: utf-8 -*-
"""Shared helpers for the academic-deck-builder scripts.

Stdlib only. Every JSON file written by this toolkit is UTF-8 (no ASCII
escaping) so page-level evidence, source locators and Chinese text stay
readable for humans and for the verifier.
"""
import json
import os
import re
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


def _rel_targets(z, names, part):
    """Return {rId: resolved_zip_part} for a part's .rels (posix paths)."""
    import posixpath
    import xml.etree.ElementTree as ET

    relp = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")
    out = {}
    if relp not in names:
        return out
    try:
        root = ET.fromstring(z.read(relp))
        for rel in root:
            rid = rel.attrib.get("Id")
            tgt = rel.attrib.get("Target") or ""
            if rid and tgt:
                out[rid] = posixpath.normpath(posixpath.join(posixpath.dirname(part), tgt))
    except Exception:
        pass
    return out


def _all_colors(el, scheme):
    out = []
    for ch in el.iter():
        tag = ch.tag.split("}")[-1]
        rgb = None
        if tag == "srgbClr":
            rgb = hex_to_rgb(ch.attrib.get("val"))
        elif tag == "schemeClr":
            v = ch.attrib.get("val", "")
            alias = {"tx1": "dk1", "bg1": "lt1", "tx2": "dk2", "bg2": "lt2"}.get(v, v)
            rgb = hex_to_rgb(scheme.get(alias))
        if rgb and rgb not in out:
            out.append(rgb)
    return out


def _avg_rgb(colors):
    if not colors:
        return None
    n = float(len(colors))
    return tuple(int(round(sum(c[i] for c in colors) / n)) for i in range(3))


def _image_bg_info(z, part, rels):
    try:
        from io import BytesIO
        from PIL import Image
    except Exception:
        return None
    try:
        rel_part = rels.get(part)
        if not rel_part or rel_part not in z.namelist():
            return None
        im = Image.open(BytesIO(z.read(rel_part))).convert("RGB")
        im = im.resize((64, 64))
        px = list(im.getdata())
        mean = _avg_rgb(px)
        by_lum = sorted(px, key=lambda c: 0.2126 * c[0] + 0.7152 * c[1] + 0.0722 * c[2])
        n = len(by_lum)
        p10 = by_lum[int(0.10 * (n - 1))]
        p90 = by_lum[int(0.90 * (n - 1))]
        samples = []
        for c in (p10, mean, p90):
            if c not in samples:
                samples.append(c)
        return {"rgb": mean, "sample_rgbs": samples, "image_part": rel_part}
    except Exception:
        return None


def _resolve_bg(bg_el, scheme, z, part, rels):
    """Resolve a <p:bg> subtree: solid/scheme/bgRef, gradient stops, or image."""
    kind = "solid"
    fill_el = None
    for ch in bg_el.iter():
        tag = ch.tag.split("}")[-1]
        if tag in ("solidFill", "gradFill", "blipFill"):
            fill_el = ch
            kind = {"solidFill": "solid", "gradFill": "gradient", "blipFill": "image"}[tag]
            break
    if fill_el is None:
        # bgRef still contains a color child
        cols = _all_colors(bg_el, scheme)
        if cols:
            return {"rgb": cols[0], "source": "master", "kind": "solid"}
        return None
    if kind == "solid":
        cols = _all_colors(fill_el, scheme)
        if cols:
            return {"rgb": cols[0], "source": "master", "kind": "solid"}
        return None
    if kind == "gradient":
        stops = []
        stops_el = None
        for ch in fill_el.iter():
            if ch.tag.split("}")[-1] == "gsLst":
                stops_el = ch
                break
        colored = _all_colors(stops_el if stops_el is not None else fill_el, scheme)
        for c in colored:
            stops.append(c)
        if not stops:
            return None
        return {"rgb": _avg_rgb(stops), "stops": stops, "sample_rgbs": stops,
                "source": "master_gradient", "kind": "gradient"}
    # image / blipFill
    rid = None
    for ch in fill_el.iter():
        if ch.tag.split("}")[-1] == "blip":
            for k, v in ch.attrib.items():
                if k.split("}")[-1] == "embed":
                    rid = v
                    break
            break
    info = _image_bg_info(z, rid, rels) if rid else None
    if info:
        info.update({"source": "master_image", "kind": "image"})
        return info
    return None


def restore_template_backgrounds(template_pptx, out_pptx):
    """Re-inject template master/layout <p:bg> (incl. gradient/image) after save.

    python-pptx serializes only solid backgrounds and drops gradient/image
    backgrounds on save. Copy the original <p:bg> XML back, plus image rels and
    media parts when needed. Returns True when any background was restored.
    """
    import posixpath
    import zipfile

    try:
        if not (template_pptx and os.path.exists(template_pptx) and os.path.exists(out_pptx)):
            return False
        with zipfile.ZipFile(template_pptx) as tz:
            tnames = tz.namelist()
            bg_parts = []
            for n in tnames:
                if n.startswith(("ppt/slideMasters/slideMaster", "ppt/slideLayouts/slideLayout")) and n.endswith(".xml"):
                    data = tz.read(n)
                    m = re.search(rb"<p:bg\b.*?</p:bg>", data, re.S)
                    if m:
                        bg_parts.append((n, m.group(0)))
            if not bg_parts:
                return False
            with zipfile.ZipFile(out_pptx) as oz:
                out_data = {n: oz.read(n) for n in oz.namelist()}
                order = [n for n in oz.namelist()]
            changed = False
            for part, bg in bg_parts:
                if part not in out_data:
                    continue
                bg2 = bg
                try:
                    trels = _rel_targets(tz, tnames, part)
                except Exception:
                    trels = {}
                embeds = re.findall(rb'r:embed="([^"]+)"', bg)
                if embeds:
                    rel_name = posixpath.join(posixpath.dirname(part), "_rels",
                                              posixpath.basename(part) + ".rels")
                    rels = out_data.get(rel_name, b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>')
                    existing_ids = set(x.decode() for x in re.findall(rb'Id="([^"]+)"', rels))
                    inject = b""
                    for rid_b in embeds:
                        rid = rid_b.decode()
                        src_target = trels.get(rid)
                        if not src_target or src_target not in tnames:
                            continue
                        newid = rid
                        k = 1
                        while newid in existing_ids:
                            newid = "rIdBgRestore%d" % k
                            k += 1
                        existing_ids.add(newid)
                        rel_tgt = posixpath.relpath(src_target, posixpath.dirname(part))
                        inject += ('<Relationship Id="%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="%s"/>'
                                   % (newid, rel_tgt)).encode("utf-8")
                        if src_target not in out_data:
                            out_data[src_target] = tz.read(src_target)
                        if newid != rid:
                            bg2 = bg2.replace(('r:embed="%s"' % rid).encode(), ('r:embed="%s"' % newid).encode())
                    if inject and b"</Relationships>" in rels:
                        rels = rels.replace(b"</Relationships>", inject + b"</Relationships>", 1)
                        out_data[rel_name] = rels
                        changed = True
                od = out_data[part]
                if re.search(rb"<p:bg\b.*?</p:bg>", od, re.S):
                    od = re.sub(rb"<p:bg\b.*?</p:bg>", lambda m: bg2, od, count=1, flags=re.S)
                else:
                    od = re.sub(rb"(<p:cSld[^>]*>)", lambda m: m.group(1) + bg2, od, count=1)
                if od != out_data[part]:
                    out_data[part] = od
                    changed = True
            # ensure content types for copied media extensions
            try:
                ct = out_data.get("[Content_Types].xml", b"")
                if ct:
                    ct2 = ct
                    for n in list(out_data.keys()):
                        if n.startswith("ppt/media/") and "." in n:
                            ext = n.rsplit(".", 1)[-1].lower()
                            if ('Extension="%s"' % ext).encode() not in ct2 and ('Extension="%s"' % ext.upper()).encode() not in ct2:
                                mime = {"png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg",
                                        "gif": "image/gif", "bmp": "image/bmp", "tif": "image/tiff"}.get(ext)
                                if mime:
                                    ct2 = ct2.replace(b"</Types>", ('<Default Extension="%s" ContentType="%s"/></Types>' % (ext, mime)).encode(), 1)
                    if ct2 != ct:
                        out_data["[Content_Types].xml"] = ct2
                        changed = True
            except Exception:
                pass
            if not changed:
                return False
            tmp = out_pptx + ".bgtmp"
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
                seen = set()
                for n in order:
                    if n in out_data:
                        zout.writestr(n, out_data[n])
                        seen.add(n)
                for n, data in out_data.items():
                    if n not in seen:
                        zout.writestr(n, data)
            os.replace(tmp, out_pptx)
            return True
    except Exception as exc:
        if os.environ.get("RESTORE_BG_DEBUG"):
            print("RESTORE_BG_ERR", repr(exc))
        return False


def read_theme_and_bg(pptx_path):
    """Read theme colors, master/layout/slide backgrounds (v5).

    Returns {"scheme", "background_rgb", "background_hex", "background_source",
             "background_kind", "sample_rgbs", "stops", "layouts": {name: info},
             "slides": [info per slide in presentation order]}.
    Handles solid/scheme/bgRef, gradient stops (average + samples), and image
    backgrounds (mean + p10/p90 luminance samples via Pillow). Layout/slide
    overrides take precedence over the master background.
    """
    import zipfile
    import xml.etree.ElementTree as ET

    scheme = {}
    bg_info = None
    default_info = {"rgb": (255, 255, 255), "source": "default", "kind": "solid",
                    "sample_rgbs": [(255, 255, 255)], "stops": []}
    layouts = {}
    slides_bgs = []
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
            master_part = None
            for mn in sorted(n for n in names if n.startswith("ppt/slideMasters/slideMaster") and n.endswith(".xml")):
                root = ET.fromstring(z.read(mn))
                for el in root.iter():
                    if el.tag.split("}")[-1] == "bg":
                        master_part = mn
                        rels = _rel_targets(z, names, mn)
                        info = _resolve_bg(el, scheme, z, None, rels)
                        if info:
                            bg_info = info
                        break
                if bg_info:
                    break
            # --- layouts: own bg or inherit master ---
            for ln in sorted(n for n in names if n.startswith("ppt/slideLayouts/slideLayout") and n.endswith(".xml")):
                root = ET.fromstring(z.read(ln))
                name = ""
                for ch in root:
                    if ch.tag.split("}")[-1] == "cSld":
                        name = ch.attrib.get("name") or ""
                        break
                if not name:
                    name = ln.rsplit("/", 1)[-1].replace(".xml", "")
                info = None
                for el in root.iter():
                    if el.tag.split("}")[-1] == "bg":
                        rels = _rel_targets(z, names, ln)
                        info = _resolve_bg(el, scheme, z, None, rels)
                        if info:
                            info = dict(info)
                            info["source"] = info["source"].replace("master_", "layout_").replace("master", "layout")
                        break
                if not info:
                    info = dict(bg_info or default_info)
                layouts[name] = info
            # --- slides in presentation order ---
            pres_part = "ppt/presentation.xml"
            pres_rels = _rel_targets(z, names, pres_part) if pres_part in names else {}
            slide_parts = []
            if pres_part in names:
                try:
                    proot = ET.fromstring(z.read(pres_part))
                    for el in proot.iter():
                        if el.tag.split("}")[-1] == "sldId":
                            for k, v in el.attrib.items():
                                if k.startswith("{") and k.split("}")[-1] == "id":
                                    tgt = pres_rels.get(v)
                                    if tgt:
                                        slide_parts.append(tgt)
                                    break
                except Exception:
                    pass
            for spart in slide_parts:
                if spart not in names:
                    continue
                sroot = ET.fromstring(z.read(spart))
                info = None
                for el in sroot.iter():
                    if el.tag.split("}")[-1] == "bg":
                        rels = _rel_targets(z, names, spart)
                        info = _resolve_bg(el, scheme, z, None, rels)
                        if info:
                            info = dict(info)
                            info["source"] = info["source"].replace("master_", "slide_").replace("master", "slide")
                        break
                if not info:
                    # inherit from its layout
                    rels = _rel_targets(z, names, spart)
                    for tgt in rels.values():
                        if "slideLayouts/" in tgt and tgt in names:
                            try:
                                lroot = ET.fromstring(z.read(tgt))
                                lname = ""
                                for ch in lroot:
                                    if ch.tag.split("}")[-1] == "cSld":
                                        lname = ch.attrib.get("name") or ""
                                        break
                                info = dict(layouts.get(lname) or bg_info or default_info)
                            except Exception:
                                pass
                            break
                slides_bgs.append(info or dict(bg_info or default_info))
    except Exception:
        pass
    if bg_info is None:
        bg_info = dict(default_info)
    bg = bg_info.get("rgb") or (255, 255, 255)
    return {
        "scheme": scheme, "background_rgb": bg, "background_hex": rgb_to_hex(bg),
        "background_source": bg_info.get("source", "default"),
        "background_kind": bg_info.get("kind", "solid"),
        "sample_rgbs": bg_info.get("sample_rgbs") or [bg],
        "stops": [rgb_to_hex(c) for c in (bg_info.get("stops") or [])],
        "image_part": bg_info.get("image_part"),
        "layouts": {k: {"rgb": v.get("rgb"), "hex": rgb_to_hex(v.get("rgb") or (255, 255, 255)),
                        "source": v.get("source", "default"), "kind": v.get("kind", "solid"),
                        "sample_rgbs": v.get("sample_rgbs") or [v.get("rgb") or (255, 255, 255)],
                        "stops": [rgb_to_hex(c) for c in (v.get("stops") or [])]}
                    for k, v in layouts.items()},
        "slides": [{"rgb": v.get("rgb"), "hex": rgb_to_hex(v.get("rgb") or (255, 255, 255)),
                    "source": v.get("source", "default"), "kind": v.get("kind", "solid"),
                    "sample_rgbs": v.get("sample_rgbs") or [v.get("rgb") or (255, 255, 255)],
                    "stops": [rgb_to_hex(c) for c in (v.get("stops") or [])]}
                   for v in slides_bgs],
    }


def timestamp():
    return time.strftime("%Y-%m-%dT%H:%M:%S%z", time.localtime())


if __name__ == "__main__":
    print("common.py: stdlib helpers, import only")
    sys.exit(0)
