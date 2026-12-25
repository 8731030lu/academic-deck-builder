# -*- coding: utf-8 -*-
"""Phase 8 (v3): merge build artifacts into the page-level evidence map and run
mechanical integrity checks (source locators, page-level support, figure refs,
quoted numbers).

Usage:
  python3 06_evidence_map.py <mainline.json> <deck_spec.json> <build_log.json>
      <render_report.json> <evidence_map.json> [<pdf_report.json>]

Checks performed (recorded under "checks"):
  A. every non-cover slide has a claim with a source locator;
  B. figure references in slide text exist in the paper figure inventory, and
     every placed figure (single `figure` or multi `figures[]`) is cited;
  C. numbers quoted in slide text appear in the paper text (cross-file match);
  C2. page-level support: when `src` names page(s) (p.3 / pp.2-4 / 第3页) and
      the pdf_report stores that page's text, quoted numbers must occur on the
      cited page, and (for CJK pages) the claim text must overlap the page;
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
num_token = re.compile(r"\d[\d,\.\u00a0]*(?:\d|\.\d)?")
PAGE_RE = re.compile(
    r"(?<![A-Za-z])(?:pp?\.?\s*|pages?\s*|第\s*)(\d+(?:\s*[-–—~]\s*\d+)?"
    r"(?:\s*[,，、]\s*\d+(?:\s*[-–—~]\s*\d+)?)*)", re.I)
PAGE_PART_RE = re.compile(r"(\d+)(?:\s*[-–—~]\s*(\d+))?")
TRIVIAL_NUMS = {"0", "1", "2", "3", "4", "5", "6", "7", "8", "9", "10", "12", "14", "16", "18", "20", "24"}

# ---- per-page full text (02 v3 stores page["text"]; old reports have previews)
page_text = {}
page_full = {}
for p in prep.get("pages") or []:
    try:
        n = int(p.get("n"))
    except Exception:
        continue
    t = p.get("text")
    if t is None:
        t = p.get("text_preview") or ""
        page_full[n] = len(t) >= int(p.get("chars") or 0)
    else:
        page_full[n] = True
    page_text[n] = t or ""


def _norm_compact(s):
    return re.sub(r"[^0-9a-z\u4e00-\u9fff]+", "", (s or "").lower())


def _keep_num(tok):
    return len(tok.replace(".", "").replace(",", "")) >= 2 and tok not in TRIVIAL_NUMS


def _src_pages(src):
    pages = set()
    for m in PAGE_RE.finditer(src or ""):
        for pm in PAGE_PART_RE.finditer(m.group(1) or ""):
            try:
                a = int(pm.group(1))
                b = int(pm.group(2) or a)
            except Exception:
                continue
            if b < a:
                a, b = b, a
            if b - a > 8:
                b = a + 8
            pages.update(range(a, b + 1))
    return sorted(pages)


def _units(text):
    """CJK bigrams + latin words (>=4 chars) used for page-support coverage."""
    units = set()
    for run in re.findall(r"[\u4e00-\u9fff]+", text or ""):
        if len(run) == 1:
            continue
        for i in range(len(run) - 1):
            units.add(run[i:i + 2])
    for w in re.findall(r"[a-zA-Z]{4,}", text or ""):
        units.add(w.lower())
    return units


def check_src_page(claim_text, src):
    """Verify that cited page(s) actually contain the claim's numbers/keywords."""
    res = {"src": src, "pages": [], "pages_available": [], "numbers_checked": [],
           "numbers_missing": [], "text_coverage": None, "cjk_page": False,
           "supported": None, "page_locator": False, "page_reliable": True}
    pages = _src_pages(src)
    res["pages"] = pages
    res["page_locator"] = bool(pages)
    avail = [n for n in pages if n in page_text and page_text[n].strip()]
    res["pages_available"] = avail
    if not avail:
        return res
    res["page_reliable"] = all(page_full.get(n, True) and len(page_text[n].strip()) >= 40 for n in avail)
    compact = _norm_compact("\n".join(page_text[n] for n in avail))
    nums = [m.group(0) for m in num_token.finditer(claim_text or "") if _keep_num(m.group(0))]
    res["numbers_checked"] = nums
    missing = [t for t in nums if _norm_compact(norm_number(t)) not in compact]
    res["numbers_missing"] = missing
    cjk_chars = len(re.findall(r"[\u4e00-\u9fff]", "".join(page_text[n] for n in avail)))
    res["cjk_page"] = cjk_chars >= 20
    units = _units(claim_text or "")
    cov = None
    if units:
        hit = sum(1 for u in units if u in compact)
        cov = round(hit / len(units), 3)
    res["text_coverage"] = cov
    weak_text = bool(res["cjk_page"] and cov is not None and len(units) >= 6 and cov < 0.12)
    res["weak_text"] = weak_text
    if missing:
        res["supported"] = False
    elif weak_text:
        res["supported"] = False
    elif cov is not None:
        res["supported"] = True
    return res


slides_out = []
issues = []
warnings = []
src_summary = {"claims": 0, "with_page_locator": 0, "page_checked": 0,
               "numbers_checked": 0, "numbers_missing": 0, "weak_text_claims": 0,
               "numbers_missing_warned": 0, "warnings": 0}

for s in spec.get("slides", []):
    bl = next((b for b in blog.get("slides", []) if b.get("id") == s.get("id")), {})
    claims = []
    for b in s.get("bullets") or []:
        claims.append({"text": b.get("text", ""), "src": b.get("src", ""), "level": b.get("level", 0)})
    if s.get("title") and (s.get("title_src") or s.get("role") != "title"):
        claims.append({"text": s["title"], "src": s.get("title_src", ""), "level": -1})
    table_spec = s.get("table") if isinstance(s.get("table"), dict) else None
    if table_spec:
        cells = []
        for hv in table_spec.get("headers") or []:
            if isinstance(hv, (list, tuple)):
                cells.extend(str(c) for c in hv)
            else:
                cells.append(str(hv))
        for rv in table_spec.get("rows") or []:
            if isinstance(rv, list):
                cells.extend(str(c) for c in rv)
        if cells:
            claims.append({"text": " | ".join(cells), "src": table_spec.get("src", ""),
                           "level": -2, "kind": "table"})

    # multi-figure support (`figures[]`) with single `figure` compatibility
    figs = []
    if s.get("figures"):
        figs = [f for f in s["figures"] if isinstance(f, dict)]
    elif s.get("figure"):
        figs = [s["figure"]]
    fig_entries = []
    for f in figs:
        fig_entries.append({
            "ref": f.get("ref"),
            "file": (f.get("file") or "").split(os.sep)[-1] if f.get("file") else None,
            "src": f.get("src"), "fit": f.get("fit"),
            "caption": f.get("caption"),
            "status": f.get("status", "ok"),
        })

    entry = {
        "id": s.get("id"),
        "role": s.get("role"),
        "layout": (bl.get("layout") or {}).get("name"),
        "master": bl.get("master"),
        "inheritance": {"slide_to_layout": bool((bl.get("layout") or {}).get("name")),
                        "backend_inherits_template": bool(blog.get("inheritance"))},
        "title": s.get("title", ""),
        "claims": claims,
        "figures": fig_entries,
        "figure": fig_entries[0] if fig_entries else None,
        "note": (s.get("note") or "")[:2000],
        "table": ({"headers": table_spec.get("headers") or [],
                   "rows": len(table_spec.get("rows") or []),
                   "src": table_spec.get("src")} if table_spec else None),
        "footer": bl.get("footer"),
        "deviations": bl.get("deviations", []),
        "overflow": (bl.get("fit") or {}).get("overflow", False),
        "render": None,
        "src_checks": [],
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
    hay = " ".join([s.get("title") or ""]
                   + [f.get("caption") or "" for f in figs]
                   + [b.get("text", "") for b in s.get("bullets") or []])
    for f in figs:
        if not f.get("ref"):
            continue
        num = re.sub(r"\D", "", f["ref"])
        if num and not re.search(r"(Fig(?:ure)?\.?\s*%s)|(图\s*%s)" % (num, num), hay):
            issues.append("slide %d: figure %s is placed but not cited in title/caption/bullets" % (
                s.get("id"), f["ref"]))

    # check C: numbers in claims appear in paper text
    unmatched = []
    for c in claims:
        for m in num_token.finditer(c["text"]):
            tok = m.group(0)
            if _keep_num(tok):
                if paper_text and norm_number(tok) not in paper_text_norm:
                    unmatched.append(tok)
    if unmatched:
        issues.append("slide %d: numbers not found in paper text: %s" % (s.get("id"), unmatched[:8]))

    # check C2: page-level support for the cited page(s)
    for c in claims:
        if not c.get("src"):
            continue
        src_summary["claims"] += 1
        chk = check_src_page(c.get("text", ""), c.get("src", ""))
        entry["src_checks"].append(chk)
        if chk["page_locator"]:
            src_summary["with_page_locator"] += 1
        if chk["pages_available"]:
            src_summary["page_checked"] += 1
            src_summary["numbers_checked"] += len(chk["numbers_checked"])
            src_summary["numbers_missing"] += len(chk["numbers_missing"])
            if chk.get("weak_text"):
                src_summary["weak_text_claims"] += 1
            if chk["numbers_missing"]:
                msg = "slide %d: number(s) %s not found on cited page %s (src=%s)" % (
                    s.get("id"), chk["numbers_missing"][:6], chk["pages_available"], c.get("src"))
                if chk.get("page_reliable", True):
                    issues.append(msg)
                else:
                    warnings.append(msg + " [page text partial/unreliable]")
                    src_summary["numbers_missing_warned"] += len(chk["numbers_missing"])
                    src_summary["warnings"] += 1
            if chk.get("weak_text"):
                warnings.append("slide %d: claim text largely absent from cited page %s (coverage %.2f)" % (
                    s.get("id"), chk["pages_available"], chk["text_coverage"]))
                src_summary["warnings"] += 1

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
coverage = {
    "mainline": bool(mainline.get("question") or mainline.get("methods")),
    "page_structure": sorted(set(roles)),
    "figure_refs": any(e.get("figures") for e in slides_out),
    "talk_logic": all((s.get("note") or "").strip() or s.get("role") == "title" for s in spec.get("slides", [])),
    "template_constraints": bool(blog.get("inheritance") is not None),
    "export_render": (rrep.get("status") == "rendered") and not (rrep.get("violations") or []),
    "page_level_sources": src_summary["page_checked"] > 0,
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
        "colors": blog.get("colors"),
        "background": blog.get("background"),
    },
    "coverage": coverage,
    "src_checks": src_summary,
    "page_text_available": sorted(page_text.keys()),
    "slides": slides_out,
    "render_violations": rrep.get("violations", []),
    "consistency": (cons or {}).get("summary"),
    "checks": {"issues": issues, "warnings": warnings, "passed": [k for k, v in coverage.items() if v]},
    "sources": {
        "mainline": MAINLINE, "deck_spec": SPEC, "build_log": BUILD_LOG,
        "render_report": RENDER, "pdf_report": PDF_REPORT,
    },
}
save_json(OUT, out)
print("EVIDENCE_MAP_OK %s" % OUT)
print("  slides=%d coverage=%s" % (len(slides_out), json.dumps(coverage, ensure_ascii=False)))
print("  src_checks=%s" % json.dumps(src_summary, ensure_ascii=False))
print("  issues=%d warnings=%d" % (len(issues), len(warnings)))
for i in issues[:20]:
    print("  CHECK:", i)
for w in warnings[:10]:
    print("  WARN:", w)
sys.exit(0)
