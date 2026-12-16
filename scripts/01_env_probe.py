# -*- coding: utf-8 -*-
"""Phase 0: probe runtime capabilities and write env_report.json.

Usage: python3 01_env_probe.py [WORKDIR]   (default /app/work)
Reports: python modules, helper binaries, and installed CJK/Latin fonts.
The orchestrating agent uses this to decide pip installs, the render path and
font fallbacks BEFORE spending model requests.
"""
import importlib
import json
import os
import platform
import sys

_THIS = os.path.dirname(os.path.abspath(__file__))
if _THIS not in sys.path:
    sys.path.insert(0, _THIS)

from common import run, save_json, which  # noqa: E402

WORKDIR = sys.argv[1] if len(sys.argv) > 1 else "/app/work"
os.makedirs(WORKDIR, exist_ok=True)
os.environ.setdefault("WORK_DIR", WORKDIR)

MODULES = ["pptx", "PIL", "numpy", "matplotlib", "fitz", "pypdf", "pdfplumber", "lxml"]
mods = {}
for m in MODULES:
    try:
        mod = importlib.import_module(m)
        mods[m] = getattr(mod, "__version__", "present")
    except Exception:
        mods[m] = None

BINS = {
    "soffice": ["soffice", "libreoffice"],
    "pdftotext": ["pdftotext"],
    "pdftoppm": ["pdftoppm"],
    "pdffonts": ["pdffonts"],
    "tesseract": ["tesseract"],
    "fc-list": ["fc-list"],
    "fc-match": ["fc-match"],
    "gs": ["gs"],
}
bins = {k: which(v) for k, v in BINS.items()}

fonts = {"zh": [], "latin": []}
if bins["fc-list"]:
    code, out, _ = run([bins["fc-list"], ":lang=zh", "family"], timeout=60)
    if code == 0:
        seen = []
        for line in out.splitlines():
            f = line.strip()
            if f and f not in seen:
                seen.append(f)
        fonts["zh"] = seen[:120]
    code, out, _ = run([bins["fc-list"], "family"], timeout=60)
    if code == 0:
        seen = []
        for line in out.splitlines():
            f = line.strip()
            if f and f not in seen:
                seen.append(f)
        fonts["latin"] = seen[:120]

report = {
    "platform": platform.platform(),
    "python": sys.version,
    "modules": mods,
    "binaries": bins,
    "fonts": fonts,
    "notes": [
        "pptx missing => scripts try one `pip install python-pptx` (cached), then fall back to pptx_min builder (no template inheritance, no notes).",
        "soffice missing => PDF/PNG rendering unavailable; deliver pptx + honest render_report and do not fabricate previews.",
        "pdffonts missing => font substitution check is skipped; note it in render_report.",
    ],
}
out = save_json(os.path.join(WORKDIR, "env_report.json"), report)
print("ENV_PROBE_OK", out)
print("  pptx=%s PIL=%s pypdf=%s fitz=%s lxml=%s" % (mods.get("pptx"), mods.get("PIL"), mods.get("pypdf"), mods.get("fitz"), mods.get("lxml")))
print("  bins=" + json.dumps({k: bool(v) for k, v in bins.items()}))
print("  zh_fonts=%d latin_fonts=%d" % (len(fonts["zh"]), len(fonts["latin"])))
if fonts["zh"]:
    print("  zh sample:", ", ".join(fonts["zh"][:8]))
sys.exit(0)
