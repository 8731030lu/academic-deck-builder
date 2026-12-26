# -*- coding: utf-8 -*-
"""Preflight validate mainline.json / deck_spec.json before 04/09.

Usage:
  python3 spec_preflight.py <case.json> <deck_spec.json> [--workdir DIR]
                            [--json-out PATH]

Exit code 0 = no errors (warnings allowed), 1 = errors found.

This validator checks the contract-level mistakes that otherwise surface only
after a full render: missing page sources, bad roles, missing figure files or
notes, page-count mismatches, malformed tables, and (most importantly) an
existing starting deck that was never adapted through 04b_deck_adapt.py.
"""
import argparse
import json
import os
import re
import sys

ALLOWED_ROLES = {"title", "agenda", "section", "content", "two_col", "figure", "closing", "blank"}
PAGE_RE = re.compile(r"(?:pp?\.\s*\d+(?:\s*[-–,，]\s*\d+)*|第\s*\d+(?:\s*[-–,，]\s*\d+)*\s*页|page\s*\d+)", re.I)
REF_RE = re.compile(r"(?:Fig(?:ure)?\.?\s*\d+|图\s*\d+)", re.I)
EXISTING_KEYS = {
    "existingdeck", "existing_deck", "existingpptx", "existing_pptx", "existingppt",
    "startdeck", "start_deck", "startingdeck", "starting_deck", "initialdeck",
    "initial_deck", "olddeck", "old_deck", "source_deck", "sourcedeck",
}


def load_json(path):
    try:
        with open(path, "r", encoding="utf-8-sig") as f:
            return json.load(f), None
    except Exception as e:
        return None, "%s: %s" % (path, e)


def norm_key(k):
    return str(k).strip().lower().replace("-", "_").replace(" ", "_")


def find_existing_deck(obj, prefix=""):
    """Return (key_path, value, base_dir_hint) for a starting-deck field."""
    found = []
    if isinstance(obj, dict):
        for k, v in obj.items():
            nk = norm_key(k)
            path = prefix + "." + str(k) if prefix else str(k)
            if nk.replace("_", "") in {x.replace("_", "") for x in EXISTING_KEYS} or (
                    ("existing" in nk or "starting" in nk or "initial" in nk) and "deck" in nk):
                if isinstance(v, str) and v.strip():
                    found.append((path, v.strip()))
                elif isinstance(v, dict):
                    for kk in ("path", "file", "pptx", "source"):
                        if isinstance(v.get(kk), str) and v[kk].strip():
                            found.append((path + "." + kk, v[kk].strip()))
                            break
            if isinstance(v, (dict, list)):
                found.extend(find_existing_deck(v, path))
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            if isinstance(v, (dict, list)):
                found.extend(find_existing_deck(v, "%s[%d]" % (prefix, i)))
    return found


def resolve_path(p, candidates):
    if not isinstance(p, str) or not p.strip():
        return None
    p = p.strip()
    if os.path.isabs(p):
        return p if os.path.exists(p) else None
    for base in list(candidates) + [os.getcwd()]:
        if not base:
            continue
        cand = os.path.abspath(os.path.join(base, p))
        if os.path.exists(cand):
            return cand
    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("case")
    ap.add_argument("spec")
    ap.add_argument("--workdir", default="")
    ap.add_argument("--json-out", default="")
    args = ap.parse_args()

    spec_path = os.path.abspath(args.spec)
    case_path = os.path.abspath(args.case)
    workdir = os.path.abspath(args.workdir) if args.workdir else os.path.abspath(
        os.environ.get("WORK_DIR") or os.path.dirname(spec_path))
    case_dir = os.path.dirname(case_path)
    spec_dir = os.path.dirname(spec_path)

    errors = []
    warnings = []
    slide_reports = []

    def err(msg):
        errors.append(msg)

    def warn(msg):
        warnings.append(msg)

    case, e = load_json(case_path)
    if case is None:
        err("case.json unreadable: %s" % e)
        case = {}
    if not isinstance(case, dict):
        err("case.json top level must be an object")
        case = {}

    spec, e = load_json(spec_path)
    if spec is None:
        err("deck_spec.json unreadable: %s" % e)
        spec = {}
    if not isinstance(spec, dict):
        err("deck_spec.json top level must be an object")
        spec = {}

    slides = spec.get("slides")
    if not isinstance(slides, list) or not slides:
        err("deck_spec.slides must be a non-empty list")
        slides = []

    # ---- case constraints -------------------------------------------------
    target = case.get("slide_count")
    if target is None and isinstance(case.get("constraints"), dict):
        target = case["constraints"].get("slide_count")
    target_int = None
    if target is not None:
        try:
            target_int = int(target)
            if target_int <= 0:
                raise ValueError
        except Exception:
            err("case.slide_count must be a positive integer (got %r)" % (target,))
            target_int = None
    if target_int is not None:
        if len(slides) != target_int:
            err("slide count mismatch: deck_spec has %d slides, case.slide_count=%d (09 requires exact equality for success)"
                % (len(slides), target_int))
    meta = spec.get("meta") if isinstance(spec.get("meta"), dict) else {}
    if target_int is not None and meta.get("slide_count_target") not in (None, target_int):
        warn("meta.slide_count_target=%r differs from case.slide_count=%d" % (meta.get("slide_count_target"), target_int))

    case_check = {}
    for key in ("paper", "template", "figures_dir"):
        val = case.get(key)
        if isinstance(val, str) and val.strip():
            rp = resolve_path(val, [case_dir, workdir])
            case_check[key] = {"value": val, "resolved": rp, "exists": bool(rp)}
            if key in ("paper", "template") and not rp:
                warn("case.%s path not found locally: %s" % (key, val))

    pdf_pages = None
    pdf_report = None
    if os.path.exists(os.path.join(workdir, "pdf_report.json")):
        pdf_report, _ = load_json(os.path.join(workdir, "pdf_report.json"))
        if isinstance(pdf_report, dict) and isinstance(pdf_report.get("pages"), list):
            pdf_pages = len(pdf_report["pages"])

    # ---- existing starting deck: must be adapted via 04b ---------------
    existing = find_existing_deck(case)
    existing_info = {"detected": bool(existing), "field": None, "path": None, "resolved": None}
    if existing:
        field, raw = existing[0]
        existing_info.update({"field": field, "path": raw,
                              "resolved": resolve_path(raw, [case_dir, workdir])})
        if not existing_info["resolved"]:
            warn("existing deck field %s points to a missing file: %s" % (field, raw))
        if meta.get("adapted") is not True:
            err("case provides existing starting deck (%s=%s) but deck_spec.meta.adapted is not true; "
                "run: python3 $S/04b_deck_adapt.py <existing.pptx> %s and edit the generated skeleton"
                % (field, raw, workdir))
        src_existing = meta.get("source_existing_deck")
        if not isinstance(src_existing, str) or not src_existing.strip():
            err("existing deck is present but deck_spec.meta.source_existing_deck is empty; "
                "use the 04b_deck_adapt.py output skeleton")
        elif existing_info["resolved"] and os.path.basename(src_existing.replace("\\", "/")) != os.path.basename(
                existing_info["resolved"].replace("\\", "/")):
            warn("meta.source_existing_deck (%s) differs from case existing deck (%s)"
                 % (src_existing, existing_info["resolved"]))
        adapt_map_path = os.path.join(workdir, "adapt_map.json")
        if not os.path.exists(adapt_map_path):
            err("existing deck adaptation requires %s (created by 04b_deck_adapt.py)" % adapt_map_path)
        else:
            am, _ = load_json(adapt_map_path)
            am_slides = am.get("slides") if isinstance(am, dict) else None
            if not isinstance(am_slides, list) or not am_slides:
                err("adapt_map.json has no slides[] entries")
            else:
                spec_adapted = [s for s in slides if isinstance(s, dict) and s.get("adapted_from")]
                if not spec_adapted:
                    warn("deck_spec has no slide with adapted_from; verify every carried slide from the old deck is retained")
                elif len(spec_adapted) < len(am_slides):
                    warn("only %d of %d old-deck slides carry adapted_from; verify no required slide was dropped"
                         % (len(spec_adapted), len(am_slides)))
                existing_info["adapt_map_slides"] = len(am_slides)
        if not any(isinstance(s, dict) and s.get("adapted_from") for s in slides):
            # already warned above; keep a summary field
            existing_info["adapted_slide_count"] = 0
        else:
            existing_info["adapted_slide_count"] = sum(
                1 for s in slides if isinstance(s, dict) and s.get("adapted_from"))

    # ---- mainline (optional but recommended) ------------------------------
    mainline_path = os.path.join(workdir, "mainline.json")
    mainline_info = {"present": os.path.exists(mainline_path), "errors": 0, "warnings": 0}
    if mainline_info["present"]:
        ml, me = load_json(mainline_path)
        if ml is None:
            err("mainline.json unreadable: %s" % me)
            mainline_info["errors"] += 1
        elif not isinstance(ml, dict):
            err("mainline.json top level must be an object")
            mainline_info["errors"] += 1
        else:
            if not isinstance(ml.get("question"), str) or not ml.get("question", "").strip():
                warn("mainline.question is empty")
                mainline_info["warnings"] += 1
            res = ml.get("results")
            if not isinstance(res, list) or not res:
                warn("mainline.results is empty; include quantitative claims with src")
                mainline_info["warnings"] += 1
            else:
                for i, r in enumerate(res):
                    if not isinstance(r, dict) or not str(r.get("claim", "")).strip():
                        warn("mainline.results[%d] has no claim text" % i)
                        mainline_info["warnings"] += 1
                    elif not str(r.get("src", "")).strip():
                        warn("mainline.results[%d] has no src" % i)
                        mainline_info["warnings"] += 1
    else:
        warn("mainline.json missing from workdir; SKILL requires the mainline before deck_spec")

    # ---- spec meta / duplicates ------------------------------------------
    if meta.get("adapted") is True and not existing:
        warn("deck_spec.meta.adapted=true but case.json has no existing deck field")

    # ---- per-slide checks -------------------------------------------------
    seen_ids = set()
    for i, s in enumerate(slides):
        sid = s.get("id", i + 1) if isinstance(s, dict) else i + 1
        rep = {"index": i + 1, "id": sid, "role": None, "title": None, "errors": 0, "warnings": 0}
        if not isinstance(s, dict):
            err("slide %s: entry must be an object" % sid)
            rep["errors"] += 1
            slide_reports.append(rep)
            continue
        role = s.get("role")
        rep["role"] = role
        if role not in ALLOWED_ROLES:
            err("slide %s: unsupported role %r (allowed: %s)" % (sid, role, ", ".join(sorted(ALLOWED_ROLES))))
            rep["errors"] += 1
        if sid in seen_ids:
            err("slide %s: duplicate slide id" % sid)
            rep["errors"] += 1
        seen_ids.add(sid)

        title = s.get("title")
        rep["title"] = title
        if role not in ("blank",) and (not isinstance(title, str) or not title.strip()):
            err("slide %s (%s): missing title" % (sid, role))
            rep["errors"] += 1

        title_src = s.get("title_src")
        if role in ("content", "two_col", "figure", "closing"):
            if not isinstance(title_src, str) or not title_src.strip():
                err("slide %s (%s): missing title_src (page/section locator for the page title)" % (sid, role))
                rep["errors"] += 1
            elif not PAGE_RE.search(title_src):
                warn("slide %s: title_src has no page locator: %r" % (sid, title_src))
                rep["warnings"] += 1

        note = s.get("note")
        if role not in ("title", "closing"):
            if not isinstance(note, str) or not note.strip():
                err("slide %s (%s): missing speaker note (required by lint for non-title/closing slides)" % (sid, role))
                rep["errors"] += 1
            elif len(note.strip()) < 12:
                warn("slide %s: speaker note is very short (%d chars)" % (sid, len(note.strip())))
                rep["warnings"] += 1

        bullets = s.get("bullets") or []
        if not isinstance(bullets, list):
            err("slide %s: bullets must be a list" % sid)
            rep["errors"] += 1
            bullets = []
        for j, b in enumerate(bullets):
            if isinstance(b, str):
                err("slide %s: bullet %d is a bare string; use {text, src, level}" % (sid, j + 1))
                rep["errors"] += 1
                continue
            if not isinstance(b, dict):
                err("slide %s: bullet %d must be an object" % (sid, j + 1))
                rep["errors"] += 1
                continue
            if not str(b.get("text", "")).strip():
                err("slide %s: bullet %d has empty text" % (sid, j + 1))
                rep["errors"] += 1
            src = b.get("src")
            if not isinstance(src, str) or not src.strip():
                # Closing / thank-you slides are allowed to carry non-claim text
                # without a page locator; content slides must cite every bullet.
                if role != "closing":
                    err("slide %s: bullet %d (%r) missing src" % (sid, j + 1, str(b.get("text", ""))[:30]))
                    rep["errors"] += 1
            elif not PAGE_RE.search(src):
                warn("slide %s: bullet %d src has no page locator: %r" % (sid, j + 1, src))
                rep["warnings"] += 1
            if pdf_pages is not None:
                for m in re.finditer(r"(\d+)", src or ""):
                    try:
                        pno = int(m.group(1))
                    except Exception:
                        continue
                    # only treat small digits preceded by page markers as pages
                    if re.search(r"(?:pp?\.\s*|第\s*|page\s*)" + str(pno), src or "", re.I) and pno > pdf_pages:
                        warn("slide %s: bullet %d cites page %d but PDF has only %d pages" % (sid, j + 1, pno, pdf_pages))
                        rep["warnings"] += 1

        figs = []
        if s.get("figure"):
            figs.append(("figure", s["figure"]))
        if isinstance(s.get("figures"), list):
            for k, f in enumerate(s["figures"]):
                figs.append(("figures[%d]" % k, f))
        all_text = " ".join([str(title or "")] + [str(b.get("text", "")) if isinstance(b, dict) else str(b) for b in bullets]
                            + [str((f or {}).get("caption", "")) if isinstance(f, dict) else "" for _, f in figs])
        for fname, f in figs:
            if not isinstance(f, dict):
                err("slide %s: %s must be an object" % (sid, fname))
                rep["errors"] += 1
                continue
            fp = f.get("file")
            if not isinstance(fp, str) or not fp.strip():
                err("slide %s: %s missing file path" % (sid, fname))
                rep["errors"] += 1
            elif not resolve_path(fp, [workdir, spec_dir, case_dir]):
                err("slide %s: %s image file not found: %s" % (sid, fname, fp))
                rep["errors"] += 1
            ref = f.get("ref")
            if not isinstance(ref, str) or not ref.strip():
                err("slide %s: %s missing ref (e.g. Fig. 1)" % (sid, fname))
                rep["errors"] += 1
            else:
                if not REF_RE.search(ref):
                    warn("slide %s: %s ref does not look like Fig. N / 图 N: %r" % (sid, fname, ref))
                    rep["warnings"] += 1
                if ref.lower() not in all_text.lower():
                    warn("slide %s: %s ref %r is not cited in title/bullets/caption; 06 may flag figure_refs"
                         % (sid, fname, ref))
                    rep["warnings"] += 1
            if not isinstance(f.get("caption"), str) or not f.get("caption", "").strip():
                warn("slide %s: %s has no caption" % (sid, fname))
                rep["warnings"] += 1
            src = f.get("src")
            if not isinstance(src, str) or not src.strip():
                warn("slide %s: %s missing src" % (sid, fname))
                rep["warnings"] += 1
            elif not PAGE_RE.search(src):
                warn("slide %s: %s src has no page locator: %r" % (sid, fname, src))
                rep["warnings"] += 1

        table = s.get("table")
        if table is not None:
            if figs:
                err("slide %s: table and figure/figures cannot share one page in v6 (split into separate slides)"
                    % sid)
                rep["errors"] += 1
            if not isinstance(table, dict):
                err("slide %s: table must be an object" % sid)
                rep["errors"] += 1
            else:
                hdr = table.get("headers")
                rows = table.get("rows")
                if not isinstance(hdr, list) or not hdr:
                    err("slide %s: table.headers must be a non-empty list" % sid)
                    rep["errors"] += 1
                if not isinstance(rows, list) or not rows:
                    err("slide %s: table.rows must be a non-empty list" % sid)
                    rep["errors"] += 1
                if not isinstance(table.get("src"), str) or not table.get("src", "").strip():
                    err("slide %s: table.src is required" % sid)
                    rep["errors"] += 1
                if isinstance(hdr, list) and isinstance(rows, list):
                    ncols = len(hdr[0]) if hdr and isinstance(hdr[0], list) else len(hdr)
                    for ri, row in enumerate(rows):
                        if not isinstance(row, list) or len(row) != ncols:
                            err("slide %s: table row %d width does not match header width %d" % (sid, ri + 1, ncols))
                            rep["errors"] += 1

        slide_reports.append(rep)

    status = "fail" if errors else ("warn" if warnings else "pass")
    report = {
        "schema_version": "spec-preflight/1.0",
        "status": status,
        "case": case_path,
        "spec": spec_path,
        "workdir": workdir,
        "case_id": case.get("case_id") if isinstance(case, dict) else None,
        "slide_count": len(slides),
        "slide_count_target": target_int,
        "existing_deck": existing_info,
        "mainline": mainline_info,
        "case_paths": case_check,
        "errors": errors,
        "warnings": warnings,
        "counts": {"errors": len(errors), "warnings": len(warnings)},
        "slides": slide_reports,
    }
    out_path = args.json_out or os.path.join(workdir, "spec_preflight_report.json")
    try:
        os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
        with open(out_path, "w", encoding="utf-8") as f:
            json.dump(report, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print("WARN could not write report %s: %s" % (out_path, e))

    for m in errors:
        print("ERROR %s" % m)
    for m in warnings:
        print("WARN  %s" % m)
    if errors:
        print("SPEC_PREFLIGHT_FAIL %s errors=%d warnings=%d" % (out_path, len(errors), len(warnings)))
        sys.exit(1)
    print("SPEC_PREFLIGHT_OK %s errors=0 warnings=%d" % (out_path, len(warnings)))
    sys.exit(0)


if __name__ == "__main__":
    main()
