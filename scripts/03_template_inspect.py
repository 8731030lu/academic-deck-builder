# -*- coding: utf-8 -*-
"""Phase 4: inventory the target template (masters, layouts, placeholders,
theme fonts/colors, existing sample slides).

Usage: python3 03_template_inspect.py <template.pptx> <WORKDIR>
Writes template_report.json (machine) + template_report.txt (human-readable).
When the backend cannot parse templates (no python-pptx), the report says so
honestly; the builder then falls back to standard layouts (pptx_min).
"""
import os
import sys

_THIS = os.path.dirname(os.path.abspath(__file__))
if _THIS not in sys.path:
    sys.path.insert(0, _THIS)

import pptxlib  # noqa: E402
from common import save_json  # noqa: E402

ARGS = sys.argv[1:]
TEMPLATE = ARGS[0]
WORKDIR = ARGS[1] if len(ARGS) > 1 else "/app/work"
os.makedirs(WORKDIR, exist_ok=True)

if not os.path.exists(TEMPLATE):
    report = {"template": TEMPLATE, "error": "template file missing",
              "fallback": "builder will use pptx_min standard layouts; template inheritance unavailable"}
    save_json(os.path.join(WORKDIR, "template_report.json"), report)
    print("TEMPLATE_MISSING", TEMPLATE)
    sys.exit(3)

deck = pptxlib.open_template(TEMPLATE)
if deck is None:
    report = {"template": TEMPLATE, "backend": pptxlib.ensure_pptx(),
              "error": "cannot parse template (python-pptx unavailable)",
              "fallback": "builder will use pptx_min standard layouts; template inheritance unavailable"}
    save_json(os.path.join(WORKDIR, "template_report.json"), report)
    print("TEMPLATE_PARSE_FAIL backend=%s" % report["backend"])
    sys.exit(4)

report = {
    "template": TEMPLATE,
    "backend": deck.backend,
    "inheritance_available": deck.inheritance,
    "slide_size_in": [deck.w_in, deck.h_in],
    "masters": deck.masters,
    "theme_fonts": deck.theme_fonts,
    "theme_colors": deck.colors,
    "layouts": deck.layouts,
    "slides": deck.slides_info(),
}
save_json(os.path.join(WORKDIR, "template_report.json"), report)

lines = []
lines.append("TEMPLATE REPORT: %s" % TEMPLATE)
lines.append("size: %.3f x %.3f in | backend: %s" % (deck.w_in, deck.h_in, deck.backend))
lines.append("theme fonts: %s" % deck.theme_fonts)
lines.append("theme colors: %s" % deck.colors)
lines.append("layouts (%d):" % len(deck.layouts))
for lay in deck.layouts:
    phs = "; ".join("[%s#%s %s@(%.2f,%.2f,%.2f,%.2f)]" % (
        p.get("type"), p.get("idx"), p.get("name") or "-",
        p.get("x") or 0, p.get("y") or 0, p.get("w") or 0, p.get("h") or 0)
        for p in lay["placeholders"])
    lines.append("  %d. %s :: %s" % (lay["idx"], lay["name"], phs or "(no placeholders)"))
lines.append("existing slides (%d):" % len(deck.slides_info()))
for s in deck.slides_info():
    lines.append("  #%d [%s]: %s" % (s["n"], s["layout"], "; ".join(
        "%s:%s" % (sh["type"].split(" ")[0], sh["text"][:60]) for sh in s["shapes"][:6])))
txt = "\n".join(lines)
with open(os.path.join(WORKDIR, "template_report.txt"), "w", encoding="utf-8") as f:
    f.write(txt + "\n")
print("TEMPLATE_INSPECT_OK %s" % os.path.join(WORKDIR, "template_report.json"))
print("  layouts=%d slides=%d inheritance=%s" % (len(deck.layouts), len(deck.slides_info()), deck.inheritance))
sys.exit(0)
