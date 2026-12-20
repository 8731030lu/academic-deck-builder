# -*- coding: utf-8 -*-
"""Local-only RENDER_HOOK (not part of the Skill): render <pptx> to <outdir>/deck.pdf
using local PowerPoint COM because this machine has no LibreOffice."""
import os
import subprocess
import sys

pptx = os.path.abspath(sys.argv[1])
outdir = os.path.abspath(sys.argv[2])
os.makedirs(outdir, exist_ok=True)
pdf = os.path.join(outdir, "deck.pdf")
ps1 = os.path.join(os.path.dirname(os.path.abspath(__file__)), "render_pdf_com.ps1")
p = subprocess.run(
    ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps1, "-Pptx", pptx, "-Pdf", pdf],
    capture_output=True, text=True, timeout=240,
)
print((p.stdout or "").strip())
if p.returncode != 0 or not os.path.exists(pdf):
    print((p.stderr or "")[-300:])
    sys.exit(1)
sys.exit(0)
