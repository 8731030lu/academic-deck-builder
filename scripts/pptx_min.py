# -*- coding: utf-8 -*-
"""Minimal PPTX builder using ONLY the Python standard library (zipfile +
string-built OOXML). Used as the last-resort backend when python-pptx cannot
be imported AND `pip install python-pptx` fails (e.g. no network).

Capabilities (deliberately reduced, honestly documented):
  - new 16:9 / 4:3 deck with one master + one blank layout (real
    slide->layout->master relationships inside the produced file),
  - per-slide title/body text boxes with latin+ea font runs, sizes, bold,
    colors, bullet levels,
  - pictures (PNG/JPEG/GIF) with aspect-preserving contain/cover placement,
  - NO speaker notes (recorded as a limitation in build_log).
This backend cannot inherit the organizer template; deck_build records
"template_inheritance": false and "backend": "pptx_min" when it is used.
"""
import os
import struct
import sys
import zipfile

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
A = NS["a"]
P = NS["p"]
R = NS["r"]


def _e(s):
    from common import esc_xml
    return esc_xml(s)


# --------------------------------------------------------------------------
# image size sniffing (stdlib)
# --------------------------------------------------------------------------
def image_size(path):
    """Return (w_px, h_px, ext) for PNG/JPEG/GIF, or None if unknown."""
    try:
        with open(path, "rb") as f:
            head = f.read(64)
    except Exception:
        return None
    if head[:8] == b"\x89PNG\r\n\x1a\n" and len(head) >= 24:
        w, h = struct.unpack(">II", head[16:24])
        return w, h, "png"
    if head[:6] in (b"\xff\xd8\xff\xe0", b"\xff\xd8\xff\xe1", b"\xff\xd8\xff\xe2", b"\xff\xd8\xff\xdb"):
        # scan for SOF0/1/2 markers
        with open(path, "rb") as f:
            data = f.read(1 << 20)
        i = 2
        n = len(data)
        while i + 9 < n:
            if data[i] != 0xFF:
                i += 1
                continue
            marker = data[i + 1]
            if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                h = struct.unpack(">H", data[i + 5 : i + 7])[0]
                w = struct.unpack(">H", data[i + 7 : i + 9])[0]
                return w, h, "jpg"
            if marker in (0xD8, 0x01) or 0xD0 <= marker <= 0xD7:
                i += 2
                continue
            seg = struct.unpack(">H", data[i + 2 : i + 4])[0]
            i += 2 + seg
        return None
    if head[:6] in (b"GIF87a", b"GIF89a"):
        w, h = struct.unpack("<HH", head[6:10])
        return w, h, "gif"
    # last resort: Pillow
    try:
        from PIL import Image

        with Image.open(path) as im:
            ext = (im.format or "png").lower()
            if ext == "jpeg":
                ext = "jpg"
            return im.size[0], im.size[1], ext
    except Exception:
        return None


# --------------------------------------------------------------------------
# OOXML fragments
# --------------------------------------------------------------------------
def _theme_xml():
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        + '<a:theme xmlns:a="%s" name="Office Theme">' % A
        + "<a:themeElements>"
        '<a:clrScheme name="Office">'
        '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
        '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
        '<a:dk2><a:srgbClr val="44546A"/></a:dk2>'
        '<a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>'
        '<a:accent1><a:srgbClr val="4472C4"/></a:accent1>'
        '<a:accent2><a:srgbClr val="ED7D31"/></a:accent2>'
        '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>'
        '<a:accent4><a:srgbClr val="FFC000"/></a:accent4>'
        '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>'
        '<a:accent6><a:srgbClr val="70AD47"/></a:accent6>'
        '<a:hlink><a:srgbClr val="0563C1"/></a:hlink>'
        '<a:folHlink><a:srgbClr val="954F72"/></a:folHlink>'
        "</a:clrScheme>"
        '<a:fontScheme name="Office">'
        '<a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>'
        '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>'
        "</a:fontScheme>"
        '<a:fmtScheme name="Office">'
        "<a:fillStyleLst>"
        '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
        '<a:gradFill rotWithShape="1"><a:gsLst>'
        '<a:gs pos="0"><a:schemeClr val="phClr"><a:lumMod val="110000"/><a:satMod val="105000"/><a:tint val="67000"/></a:schemeClr></a:gs>'
        '<a:gs pos="50000"><a:schemeClr val="phClr"><a:lumMod val="105000"/><a:satMod val="103000"/><a:tint val="73000"/></a:schemeClr></a:gs>'
        '<a:gs pos="100000"><a:schemeClr val="phClr"><a:lumMod val="105000"/><a:satMod val="109000"/><a:tint val="81000"/></a:schemeClr></a:gs>'
        '</a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>'
        '<a:gradFill rotWithShape="1"><a:gsLst>'
        '<a:gs pos="0"><a:schemeClr val="phClr"><a:satMod val="103000"/><a:lumMod val="102000"/><a:tint val="94000"/></a:schemeClr></a:gs>'
        '<a:gs pos="50000"><a:schemeClr val="phClr"><a:satMod val="110000"/><a:lumMod val="100000"/><a:shade val="100000"/></a:schemeClr></a:gs>'
        '<a:gs pos="100000"><a:schemeClr val="phClr"><a:lumMod val="99000"/><a:satMod val="120000"/><a:shade val="78000"/></a:schemeClr></a:gs>'
        '</a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>'
        "</a:fillStyleLst>"
        "<a:lnStyleLst>"
        '<a:ln w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>'
        '<a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>'
        '<a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>'
        "</a:lnStyleLst>"
        "<a:effectStyleLst>"
        "<a:effectStyle><a:effectLst/></a:effectStyle>"
        "<a:effectStyle><a:effectLst/></a:effectStyle>"
        "<a:effectStyle><a:effectLst/></a:effectStyle>"
        "</a:effectStyleLst>"
        "<a:bgFillStyleLst>"
        '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
        '<a:solidFill><a:schemeClr val="phClr"><a:tint val="95000"/><a:satMod val="170000"/></a:schemeClr></a:solidFill>'
        '<a:gradFill rotWithShape="1"><a:gsLst>'
        '<a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="93000"/><a:satMod val="150000"/><a:shade val="98000"/><a:lumMod val="102000"/></a:schemeClr></a:gs>'
        '<a:gs pos="50000"><a:schemeClr val="phClr"><a:tint val="98000"/><a:satMod val="130000"/><a:shade val="90000"/><a:lumMod val="103000"/></a:schemeClr></a:gs>'
        '<a:gs pos="100000"><a:schemeClr val="phClr"><a:shade val="63000"/><a:satMod val="120000"/></a:schemeClr></a:gs>'
        '</a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>'
        "</a:bgFillStyleLst>"
        "</a:fmtScheme>"
        "</a:themeElements>"
        "<a:objectDefaults/>"
        "<a:extraClrSchemeLst/>"
        "</a:theme>"
    )


def _master_xml():
    lvls = "".join(
        '<a:lvl%dpPr marL="%d" indent="%d" algn="l" defTabSz="914400">'
        '<a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill>'
        '<a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/></a:defRPr></a:lvl%dpPr>'
        % (lvl, mar, ind, lvl)
        for lvl, mar, ind in [
            (1, 342900, -342900), (2, 457200, -228600), (3, 685800, -228600),
            (4, 914400, -228600), (5, 1143000, -228600), (6, 1371600, -228600),
            (7, 1600200, -228600), (8, 1828800, -228600), (9, 2057400, -228600),
        ]
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        + '<p:sldMaster xmlns:a="%s" xmlns:r="%s" xmlns:p="%s">' % (A, R, P)
        + "<p:cSld><p:bg><p:bgPr>"
        + '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>'
        + "<a:effectLst/></p:bgPr></p:bg>"
        + "<p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/>"
        + "<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>"
        + '<a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
        + '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm>'
        + "</p:grpSpPr></p:spTree></p:cSld>"
        + '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" '
        + 'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" '
        + 'hlink="hlink" folHlink="folHlink"/>'
        + '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
        + "<p:txStyles>"
        + '<p:titleStyle><a:lvl1pPr algn="l" defTabSz="914400"><a:defRPr sz="4400" kern="1200">'
        + '<a:solidFill><a:schemeClr val="tx1"/></a:solidFill>'
        + '<a:latin typeface="+mj-lt"/><a:ea typeface="+mj-ea"/></a:defRPr></a:lvl1pPr></p:titleStyle>'
        + "<p:bodyStyle>%s</p:bodyStyle>" % lvls
        + '<p:otherStyle><a:defPPr><a:defRPr lang="en-US"/></a:defPPr>'
        + '<a:lvl1pPr algn="l" defTabSz="914400"><a:defRPr sz="1800">'
        + '<a:solidFill><a:schemeClr val="tx1"/></a:solidFill>'
        + '<a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/></a:defRPr></a:lvl1pPr></p:otherStyle>'
        + "</p:txStyles></p:sldMaster>"
    )


def _layout_xml():
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        + '<p:sldLayout xmlns:a="%s" xmlns:r="%s" xmlns:p="%s" type="blank" preserve="1">' % (A, R, P)
        + '<p:cSld name="Blank">'
        + "<p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/>"
        + "<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>"
        + '<a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
        + '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm>'
        + "</p:grpSpPr></p:spTree></p:cSld>"
        + "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>"
        + "</p:sldLayout>"
    )


def _run_xml(text, size_pt, bold, color, latin, ea):
    b = ' b="1"' if bold else ""
    return (
        "<a:r><a:rPr lang=\"zh-CN\" altLang=\"en-US\" sz=\"%d\"%s dirty=\"0\">"
        % (int(size_pt * 100), b)
        + '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % color
        + '<a:latin typeface="%s"/><a:ea typeface="%s"/></a:rPr><a:t>%s</a:t></a:r>'
        % (_e(latin), _e(ea), _e(text))
    )


def _p_xml(paragraph, size_pt, latin, ea, color):
    """paragraph: {runs:[{text,bold}], level, bullet, align}"""
    level = int(paragraph.get("level", 0))
    mar = 274320 * level
    ppr = '<a:pPr algn="%s" marL="%d" indent="%d">' % (
        paragraph.get("align", "l"), mar, -274320 if paragraph.get("bullet", True) else 0)
    if paragraph.get("bullet", True):
        ppr += '<a:buFont typeface="Arial" pitchFamily="34" charset="0"/>' + '<a:buChar char="\u2022"/>'
    else:
        ppr += "<a:buNone/>"
    ppr += "</a:pPr>"
    runs = "".join(_run_xml(r.get("text", ""), size_pt, r.get("bold", False), color, latin, ea)
                   for r in paragraph.get("runs", []) if r.get("text"))
    return "<a:p>%s%s</a:p>" % (ppr, runs)


def _txbody_xml(paragraphs, size_pt, latin, ea, color, wrap=True):
    body = '<a:bodyPr wrap="%s" rtlCol="0">' % ("square" if wrap else "none") + "<a:spAutoFit/></a:bodyPr>"
    ps = "".join(_p_xml(p, size_pt, latin, ea, color) for p in paragraphs)
    return "<p:txBody>%s<a:lstStyle/>%s</p:txBody>" % (body, ps)


def _sp_xml(shape_id, name, ph_type, x, y, w, h, paragraphs, size_pt, latin, ea, color, wrap=True):
    ph = '<p:nvPr><p:ph type="%s"/></p:nvPr>' % ph_type if ph_type else "<p:nvPr/>"
    return (
        "<p:sp><p:nvSpPr><p:cNvPr id=\"%d\" name=\"%s\"/><p:cNvSpPr txBox=\"1\"/>%s</p:nvSpPr>" % (shape_id, _e(name), ph)
        + "<p:spPr><a:xfrm><a:off x=\"%d\" y=\"%d\"/><a:ext cx=\"%d\" cy=\"%d\"/></a:xfrm>" % (x, y, w, h)
        + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>'
        + _txbody_xml(paragraphs, size_pt, latin, ea, color, wrap)
        + "</p:sp>"
    )


def _pic_xml(shape_id, name, r_id, x, y, w, h):
    return (
        "<p:pic><p:nvPicPr><p:cNvPr id=\"%d\" name=\"%s\"/><p:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>" % (shape_id, _e(name))
        + '<p:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' % r_id
        + "<p:spPr><a:xfrm><a:off x=\"%d\" y=\"%d\"/><a:ext cx=\"%d\" cy=\"%d\"/></a:xfrm>" % (x, y, w, h)
        + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
    )


# --------------------------------------------------------------------------
# deck object
# --------------------------------------------------------------------------
DEFAULT_LATIN = "Calibri"
DEFAULT_EA = "Noto Sans CJK SC"


class MinDeck(object):
    """Stdlib-only pptx builder. See module docstring for the honest limits."""

    def __init__(self, w_in=13.333, h_in=7.5):
        from common import in_emu

        self.w_in = w_in
        self.h_in = h_in
        self.cx = in_emu(w_in)
        self.cy = in_emu(h_in)
        self.backend = "pptx_min"
        self.inheritance = False
        self.theme_fonts = {"major_latin": "Calibri Light", "minor_latin": DEFAULT_LATIN,
                            "major_ea": DEFAULT_EA, "minor_ea": DEFAULT_EA}
        self.colors = {"dk1": "000000", "lt1": "FFFFFF", "accent1": "4472C4", "accent2": "ED7D31"}
        # Six role layouts (all implemented as positioning rules on one blank layout)
        self.layouts = [
            {"idx": 0, "name": "Title Slide", "placeholders": []},
            {"idx": 1, "name": "Section Header", "placeholders": []},
            {"idx": 2, "name": "Title and Content", "placeholders": []},
            {"idx": 3, "name": "Two Content", "placeholders": []},
            {"idx": 4, "name": "Picture with Caption", "placeholders": []},
            {"idx": 5, "name": "Blank", "placeholders": []},
        ]
        self.slides = []

    def add_slide(self, layout_idx):
        s = MinSlide(self, layout_idx)
        self.slides.append(s)
        return s

    def save(self, path):
        d = os.path.dirname(os.path.abspath(path))
        os.makedirs(d, exist_ok=True)
        parts = {}
        slide_xml = []
        content_overrides = []
        rels_pres = [
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>',
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>',
            '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" Target="viewProps.xml"/>',
            '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>',
            '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>',
        ]
        sld_ids = []
        for n, s in enumerate(self.slides, start=1):
            rels_slide = [
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>',
            ]
            for img in s.images:
                rid = "rId%d" % (1 + len(rels_slide))
                rels_slide.append(
                    '<Relationship Id="%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/%s"/>'
                    % (rid, img["part"])
                )
            parts["ppt/slides/slide%d.xml" % n] = s.to_xml(n)
            parts["ppt/slides/_rels/slide%d.xml.rels" % n] = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">%s</Relationships>'
                % "".join(rels_slide)
            )
            content_overrides.append(
                '<Override PartName="/ppt/slides/slide%d.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' % n
            )
            sld_ids.append(n)
            rels_pres.append(
                '<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide%d.xml"/>'
                % (6 + n, n)
            )
            for img in s.images:
                parts["ppt/media/" + img["part"]] = img["data"]
                ext = img["part"].rsplit(".", 1)[-1].lower()
                ctype = "image/png" if ext == "png" else "image/jpeg"
                content_overrides.append(
                    '<Override PartName="/ppt/media/%s" ContentType="%s"/>' % (img["part"], ctype)
                )

        parts["[Content_Types].xml"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Default Extension="png" ContentType="image/png"/>'
            '<Default Extension="jpg" ContentType="image/jpeg"/>'
            '<Default Extension="jpeg" ContentType="image/jpeg"/>'
            '<Default Extension="gif" ContentType="image/gif"/>'
            '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
            '<Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>'
            '<Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>'
            '<Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>'
            '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
            '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
            '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
            '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
            '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
            + "".join(content_overrides)
            + "</Types>"
        )
        parts["_rels/.rels"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
            '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
            "</Relationships>"
        )
        parts["ppt/presentation.xml"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            + '<p:presentation xmlns:a="%s" xmlns:r="%s" xmlns:p="%s" saveSubsetFonts="1">' % (A, R, P)
            + '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
            + "<p:sldIdLst>%s</p:sldIdLst>" % "".join(
                '<p:sldId id="%d" r:id="rId%d"/>' % (255 + n, 6 + n) for n in sld_ids
            )
            + '<p:sldSz cx="%d" cy="%d"/>' % (self.cx, self.cy)
            + '<p:notesSz cx="6858000" cy="9144000"/>'
            + "</p:presentation>"
        )
        parts["ppt/_rels/presentation.xml.rels"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">%s</Relationships>'
            % "".join(rels_pres)
        )
        parts["ppt/presProps.xml"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            + '<p:presentationPr xmlns:a="%s" xmlns:r="%s" xmlns:p="%s"/>' % (A, R, P)
        )
        parts["ppt/viewProps.xml"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            + '<p:viewPr xmlns:a="%s" xmlns:r="%s" xmlns:p="%s">' % (A, R, P)
            + "<p:normalViewPr/><p:slideViewPr><p:cSldViewPr>"
            + "<p:cViewPr varScale=\"1\"><p:scale><a:sx n=\"100\" d=\"100\"/><a:sy n=\"100\" d=\"100\"/></p:scale><p:origin x=\"0\" y=\"0\"/></p:cViewPr>"
            + "<p:guideLst/></p:cSldViewPr></p:slideViewPr>"
            + "<p:notesTextViewPr/><p:gridSpacing cx=\"72008\" cy=\"72008\"/></p:viewPr>"
        )
        parts["ppt/tableStyles.xml"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            + '<a:tblStyleLst xmlns:a="%s" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>' % A
        )
        parts["ppt/theme/theme1.xml"] = _theme_xml()
        parts["ppt/slideMasters/slideMaster1.xml"] = _master_xml()
        parts["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
            "</Relationships>"
        )
        parts["ppt/slideLayouts/slideLayout1.xml"] = _layout_xml()
        parts["ppt/slideLayouts/_rels/slideLayout1.xml.rels"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
            "</Relationships>"
        )
        parts["docProps/core.xml"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
            'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
            '<dc:title>Academic deck (pptx_min backend)</dc:title>'
            '<dc:creator>academic-deck-builder</dc:creator>'
            '<cp:lastModifiedBy>academic-deck-builder</cp:lastModifiedBy>'
            '<cp:revision>1</cp:revision></cp:coreProperties>'
        )
        parts["docProps/app.xml"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
            'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
            "<Application>Academic Deck Builder</Application><Company>academic-deck-builder</Company>"
            "<AppVersion>12.0000</AppVersion></Properties>"
        )
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for name, data in parts.items():
                if isinstance(data, str):
                    data = data.encode("utf-8")
                z.writestr(name, data)
        # self-check
        with zipfile.ZipFile(path, "r") as z:
            bad = z.testzip()
        if bad:
            raise RuntimeError("zip self-check failed at %s" % bad)
        return path


class MinSlide(object):
    def __init__(self, deck, layout_idx):
        self.deck = deck
        self.layout_idx = layout_idx
        self.shapes = []  # xml fragments
        self.images = []  # {part, data}
        self._next_id = 2

    def _add(self, xml):
        self.shapes.append(xml)

    def title_box(self, text_runs, size_pt=28, bold=True, color="1F1F1F", x=None, y=None, w=None, h=None):
        from common import in_emu

        if x is None:
            x = in_emu(0.5)
        if y is None:
            y = in_emu(0.3)
        if w is None:
            w = in_emu(self.deck.w_in - 1.0)
        if h is None:
            h = in_emu(1.0)
        paras = [{"runs": [{"text": t, "bold": bold} for t in text_runs], "level": 0, "bullet": False, "align": "l"}]
        self._add(_sp_xml(self._next_id, "Title", "title", x, y, w, h, paras, size_pt,
                          self.deck.theme_fonts["major_latin"], self.deck.theme_fonts["major_ea"], color))
        self._next_id += 1

    def body_box(self, paragraphs, size_pt=18, color="1F1F1F", x=None, y=None, w=None, h=None):
        from common import in_emu

        if x is None:
            x = in_emu(0.5)
        if y is None:
            y = in_emu(1.5)
        if w is None:
            w = in_emu(self.deck.w_in - 1.0)
        if h is None:
            h = in_emu(self.deck.h_in - 2.2)
        self._add(_sp_xml(self._next_id, "Body", "body", x, y, w, h, paragraphs, size_pt,
                          self.deck.theme_fonts["minor_latin"], self.deck.theme_fonts["minor_ea"], color))
        self._next_id += 1

    def text_box(self, paragraphs, size_pt, color, x, y, w, h, name="Text"):
        self._add(_sp_xml(self._next_id, name, None, x, y, w, h, paragraphs, size_pt,
                          self.deck.theme_fonts["minor_latin"], self.deck.theme_fonts["minor_ea"], color))
        self._next_id += 1

    def picture(self, path, x, y, w, h, fit="contain"):
        from common import in_emu

        info = image_size(path)
        if info is None:
            raise ValueError("cannot determine image size for %s" % path)
        iw, ih, ext = info
        scale = min(w / iw, h / ih) if fit == "contain" else max(w / iw, h / ih)
        dw = int(round(iw * scale))
        dh = int(round(ih * scale))
        dx = x + (w - dw) // 2
        dy = y + (h - dh) // 2
        k = len(self.images)
        part = "image%d.%s" % (k + 1, ext)
        with open(path, "rb") as f:
            data = f.read()
        self.images.append({"part": part, "data": data})
        rid = "rId%d" % (2 + k)
        self._add(_pic_xml(self._next_id, "Picture", rid, dx, dy, dw, dh))
        self._next_id += 1
        return {"x": dx, "y": dy, "w": dw, "h": dh, "scale": scale, "fit": fit}

    def set_notes(self, text):
        # pptx_min backend: no notes part support (documented limitation)
        self.notes = text

    def to_xml(self, n):
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            + '<p:sld xmlns:a="%s" xmlns:r="%s" xmlns:p="%s">' % (A, R, P)
            + '<p:cSld name="Slide %d"><p:spTree>' % n
            + "".join(self.shapes)
            + "</p:spTree></p:cSld>"
            + "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>"
            + "</p:sld>"
        )


if __name__ == "__main__":
    print("pptx_min.py: stdlib-only minimal pptx builder (last-resort backend)")
    sys.exit(0)
