# -*- coding: utf-8 -*-
"""Phase 8: merge build artifacts into the page-level evidence map and run
mechanical integrity checks (source locators, figure refs, quoted numbers).

Usage:
  python3 06_evidence_map.py <mainline.json> <deck_spec.json> <build_log.json>
      <render_report.json> <evidence_map.json> [<pdf_report.json>]

Checks performed (recorded under "checks"):
  A. every slide has a claim with a source locator;
  B. figure references in slide text exist in the paper figure inventory;
  C. numbers quoted in slide text appear in the paper text (cross-file match);
  D. speaker notes present on content slides;
  E. template inheritance recorded and deviations listed;
  F. render status / per-page previews present.
Writes evidence_map.json and prints CHECK results for the agent to fix issues.
"""
import json
import os
import re
import sys

_THIS = os.path.dirname(os.path.abspath(__file__))
if _THIS not in sys.path:
    sys.path.insert(0, _THIS)

from common import load_json, norm_number, save_json  # noqa: E402

MAINLINE = sys.argv[1]
SPEC = sys.argv[2]
BUILD_LOG = sys.argv[3]
RENDER = sys.argv[4]
OUT = sys.argv[5]
PDF_REPORT = sys.argv[6] if len(sys.argv) > 6 else None

mainline = load_json(MAINLINE, {})
spec = load_json(SPEC, {})
blog = load_json(BUILD_LOG, {})
rrep = load_json(RENDER, {})
prep = load_json(PDF_REPORT, {}) if PDF_REPORT else {}
cons = load_json(os.path.join(os.path.dirname(os.path.abspath(RENDER)), "consistency_report.json"), None) \
    or load_json(os.path.join(os.environ.get("WORK_DIR", "/app/work"), "consistency_report.json"), None) \
    or load_json(os.path.join(os.path.dirname(os.path.abspath(BUILD_LOG)), "consistency_report.json"), None) \
    or {}

paper_text = prep.get("full_text", "")
paper_text_norm = norm_number(paper_text)
paper_figs = mainline.get("figures") or []
fig_refs_known = {f.get("ref") for f in paper_figs if f.get("ref")}

slides_out = []
issues = []
num_token = re.compile(r"\d[\d,\.\u00a0]*(?:\d|\.\d)?")

for s in spec.get("slides", []):
    bl = next((b for b in blog.get("slides", []) if b.get("id") == s.get("id")), {})
    claims = []
    for b in s.get("bullets") or []:
        claims.append({"text": b.get("text", ""), "src": b.get("src", ""), "level": b.get("level", 0)})
    if s.get("title") and (s.get("title_src") or s.get("role") != "title"):
        claims.append({"text": s["title"], "src": s.get("title_src", ""), "level": -1})
    fig = s.get("figure") or {}
    entry = {
        "id": s.get("id"),
        "role": s.get("role"),
        "layout": (bl.get("layout") or {}).get("name"),
        "master": bl.get("master"),
        "inheritance": {"slide_to_layout": bool((bl.get("layout") or {}).get("name")),
                        "backend_inherits_template": bool(blog.get("inheritance"))},
        "title": s.get("title", ""),
        "claims": claims,
        "figure": {"ref": fig.get("ref"), "file": (fig.get("file") or "").split(os.sep)[-1] if fig.get("file") else None,
                   "src": fig.get("src"), "fit": fig.get("fit"), "status": fig.get("status", "ok")} if fig else None,
        "note": (s.get("note") or "")[:2000],
        "footer": bl.get("footer"),
        "deviations": bl.get("deviations", []),
        "overflow": (bl.get("fit") or {}).get("overflow", False),
        "render": None,
    }
    # render row
    rr = None
    for p in rrep.get("per_page", []):
        if p.get("page") == s.get("id"):
            rr = p
            break
    entry["render"] = {"png": rr.get("png") if rr else None, "ok": bool(rr and rr.get("ok")),
                       "token_coverage": (rr or {}).get("token_coverage"),
                       "violations": (rr or {}).get("violations", 0)}

    # check A: claim + src on every non-cover slide
    if s.get("role") != "title":
        srcs = [c["src"] for c in claims if c["src"]]
        if not srcs:
            issues.append("slide %d: no source locator" % s.get("id"))
        if not [c for c in claims if c["src"]]:
            issues.append("slide %d: no sourced claim" % s.get("id"))
    # check B: figure refs in text exist in inventory; and every placed figure is cited
    for c in claims:
        for m in re.finditer(r"Fig(?:ure)?\.?\s*(\d+)|图\s*(\d+)", c["text"]):
            refn = m.group(1) or m.group(2)
            key = "Fig. %s" % refn
            if fig_refs_known and key not in fig_refs_known and not any(key in f for f in fig_refs_known):
                issues.append("slide %d: text mentions %s but mainline figure inventory lacks it" % (s.get("id"), key))
    if fig and fig.get("ref"):
        num = re.sub(r"\D", "", fig["ref"])
        hay = " ".join([s.get("title") or "", fig.get("caption") or ""] + [b.get("text", "") for b in s.get("bullets") or []])
        if num and not re.search(r"(Fig(?:ure)?\.?\s*%s)|(图\s*%s)" % (num, num), hay):
            issues.append("slide %d: figure %s is placed but not cited in title/caption/bullets" % (s.get("id"), fig["ref"]))
    # check C: numbers in claims appear in paper text
    unmatched = []
    for c in claims:
        for m in num_token.finditer(c["text"]):
            tok = m.group(0)
            if len(tok.replace(".", "").replace(",", "")) >= 2 and tok not in ("0", "1", "2", "3", "4", "5", "6", "7", "8", "9", "10", "12", "14", "16", "18", "20", "24"):
                if paper_text and norm_number(tok) not in paper_text_norm:
                    unmatched.append(tok)
    if unmatched:
        issues.append("slide %d: numbers not found in paper text: %s" % (s.get("id"), unmatched[:8]))
    # check D: notes
    if s.get("role") in ("content", "two_col", "figure", "closing") and not (s.get("note") or "").strip():
        issues.append("slide %d: missing speaker notes" % s.get("id"))
    # check E: deviations recorded
    entry["has_deviations_record"] = "deviations" in bl
    # check F: render
    if entry["render"]["png"] is None and s.get("role") != "title":
        issues.append("slide %d: no rendered preview" % s.get("id"))
    slides_out.append(entry)

roles = [s.get("role") for s in spec.get("slides", [])]
for v in rrep.get("violations", []) or []:
    issues.append("render violation p%s %s: %s" % (v.get("page"), v.get("type"), v.get("detail", "")[:120]))
if cons:
    for c in (cons.get("checks") or []):
        if not c.get("passed"):
            issues.append("consistency lint FAIL %s: %s" % (c.get("id"), (c.get("failures") or [])[:3]))
    for sub in blog.get("font_substitutions", []) or []:
        pass
coverage = {
    "mainline": bool(mainline.get("question") or mainline.get("methods")),
    "page_structure": sorted(set(roles)),
    "figure_refs": any(e.get("figure") and e["figure"].get("ref") for e in slides_out),
    "talk_logic": all((s.get("note") or "").strip() or s.get("role") == "title" for s in spec.get("slides", [])),
    "template_constraints": bool(blog.get("inheritance") is not None),
    "export_render": (rrep.get("status") == "rendered") and not (rrep.get("violations") or []),
}

out = {
    "schema_version": "2.0",
    "case_id": mainline.get("case_id") or spec.get("meta", {}).get("case_id"),
    "deck": {
        "template": blog.get("template"),
        "backend": blog.get("backend"),
        "inheritance": blog.get("inheritance"),
        "slide_size_in": blog.get("slide_size_in"),
        "slide_count": len(slides_out),
        "fonts": blog.get("fonts"),
        "font_substitutions": blog.get("font_substitutions", []),
        "template_parse_error": blog.get("template_parse_error"),
    },
    "coverage": coverage,
    "slides": slides_out,
    "render_violations": rrep.get("violations", []),
    "consistency": (cons or {}).get("summary"),
    "checks": {"issues": issues, "passed": [k for k, v in coverage.items() if v]},
    "sources": {
        "mainline": MAINLINE, "deck_spec": SPEC, "build_log": BUILD_LOG,
        "render_report": RENDER, "pdf_report": PDF_REPORT,
    },
}
save_json(OUT, out)
print("EVIDENCE_MAP_OK %s" % OUT)
print("  slides=%d coverage=%s" % (len(slides_out), json.dumps(coverage, ensure_ascii=False)))
print("  issues=%d" % len(issues))
for i in issues[:20]:
    print("  CHECK:", i)
sys.exit(0)
