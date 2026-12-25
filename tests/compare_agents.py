#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Paired base-Agent vs Skill-Agent comparison harness (local artifacts only).

This script does NOT run an Agent or call any API. It reads artifacts left by
two Agent trajectories that used the same model, tools and budget, extracts
pre-registered metrics from deck/result/render/lint/evidence JSON files, and
writes a JSON + Markdown report. Blind visual review (15 points) is manual and
must be supplied separately; the automated subtotal covers 85 points.

Usage:
  python compare_agents.py --base runs/base --skill runs/skill --out cmp.json --markdown cmp.md
  python compare_agents.py --base b1 b2 b3 --skill s1 s2 s3 --case "paper-A"
  python compare_agents.py --selftest

Input directory may be an output directory (result.json/deck.pptx at top level)
or contain those files in a known subfolder; the harness searches recursively
for the first matching artifacts.
"""
import argparse
import json
import os
import statistics
import sys
import tempfile

RUBRIC_VERSION = "1.0"
WEIGHTS = {
    "format_template": 20,
    "content_evidence": 25,
    "deliverable": 15,
    "reliability": 15,
    "efficiency_rework": 10,
    # blind_visual: 15, manual and not computed here
}
AUTOMATED_TOTAL = sum(WEIGHTS.values())


def _load(path, default=None):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default


def _find(root, name):
    """Find a file by exact basename (prefers shallower paths)."""
    direct = os.path.join(root, name)
    if os.path.isfile(direct):
        return direct
    hits = []
    for dp, _dn, fn in os.walk(root):
        if name in fn:
            p = os.path.join(dp, name)
            hits.append((p.count(os.sep), p))
    if not hits:
        return None
    hits.sort()
    return hits[0][1]


def _find_any(root, names):
    for n in names:
        p = _find(root, n)
        if p:
            return p
    return None


def extract_metrics(root):
    """Extract comparable metrics from one run directory."""
    root = os.path.abspath(root)
    p_result = _find(root, "result.json")
    p_render = _find(root, "render_report.json")
    p_build = _find(root, "build_log.json")
    p_lint = _find(root, "consistency_report.json")
    p_evidence = _find(root, "evidence_map.json")
    p_repair = _find(root, "repair_log.json")
    p_stages = _find(root, "finalize_stages.json")
    p_deck = _find(root, "deck.pptx")
    p_pdf = _find(root, "deck.pdf")
    p_meta = _find_any(root, ["run_meta.json", "agent_meta.json", "telemetry.json"])
    res = _load(p_result, {}) if p_result else {}
    rend = _load(p_render, {}) if p_render else {}
    build = _load(p_build, {}) if p_build else {}
    lint = _load(p_lint, {}) if p_lint else {}
    ev = _load(p_evidence, {}) if p_evidence else {}
    rep = _load(p_repair, {}) if p_repair else {}
    stages = _load(p_stages, {}) if p_stages else {}
    meta = _load(p_meta, {}) if p_meta else {}

    checks = lint.get("checks") or []
    lint_passed = sum(1 for c in checks if isinstance(c, dict) and c.get("passed") is True)
    lint_total = len(checks)
    lint_ratio = (lint_passed / float(lint_total)) if lint_total else None

    ev_checks = ev.get("checks") or {}
    ev_true = sum(1 for v in ev_checks.values() if v is True)
    ev_total = len(ev_checks)
    src = ev.get("src_summary") or {}
    claims = int(src.get("claims") or 0)
    with_loc = int(src.get("with_page_locator") or 0)
    numbers_checked = int(src.get("numbers_checked") or 0)
    mismatches = int(src.get("numbers_mismatched") or src.get("numbers_missing") or 0)
    warnings = ev.get("evidence_warnings")
    if warnings is None:
        warnings = ev.get("warnings") or []

    slides = build.get("slides") or []
    n_tables_native = sum(1 for s in slides if (s.get("table") or {}).get("native") is True)
    n_tables_all = sum(1 for s in slides if s.get("table"))
    n_figs = sum(len(s.get("figures") or []) for s in slides)
    deviations = sum(len(s.get("deviations") or []) for s in slides)
    if not deviations and isinstance(build.get("deviations"), list):
        deviations = len(build.get("deviations"))

    r_rounds = rep.get("rounds") or []
    actions = sum(len(r.get("actions") or []) for r in r_rounds)
    unresolved = res.get("uncertainty") or []
    stage_list = stages.get("stages") or []
    stage_s = sum(float(s.get("elapsed_s") or 0) for s in stage_list) if stage_list else None

    deck_size = os.path.getsize(p_deck) if p_deck and os.path.isfile(p_deck) else None
    pdf_size = os.path.getsize(p_pdf) if p_pdf and os.path.isfile(p_pdf) else None
    return {
        "root": root,
        "artifacts": {
            "result": bool(p_result), "render_report": bool(p_render),
            "build_log": bool(p_build), "consistency_report": bool(p_lint),
            "evidence_map": bool(p_evidence), "deck_pptx": bool(p_deck),
            "deck_pdf": bool(p_pdf), "repair_log": bool(p_repair),
        },
        "status": res.get("status") or rend.get("status"),
        "slide_count": res.get("slide_count") or rend.get("slide_count_pptx") or len(slides),
        "target_slides": res.get("slide_count_target") or res.get("target_slide_count"),
        "uncertainty_count": len(unresolved) if isinstance(unresolved, list) else 0,
        "render": {
            "status": rend.get("status"),
            "engine": rend.get("render_engine"),
            "page_count_match": rend.get("page_count_match"),
            "violations": len(rend.get("violations") or []),
            "issues": len(rend.get("issues") or []),
        },
        "lint": {"passed": lint_passed, "total": lint_total, "ratio": lint_ratio,
                 "failed": lint_total - lint_passed},
        "evidence": {
            "checks_true": ev_true, "checks_total": ev_total,
            "claims": claims, "with_page_locator": with_loc,
            "page_located_ratio": (with_loc / float(claims)) if claims else None,
            "numbers_checked": numbers_checked, "numbers_mismatched": mismatches,
            "warnings": len(warnings) if isinstance(warnings, list) else 0,
            "issues_count": len(ev.get("issues") or []),
        },
        "deliverable": {
            "deck_exists": bool(p_deck), "pdf_exists": bool(p_pdf),
            "deck_bytes": deck_size, "pdf_bytes": pdf_size,
            "native_tables": n_tables_native, "tables": n_tables_all,
            "figures": n_figs,
        },
        "repair": {"rounds": len(r_rounds), "actions": actions,
                   "converged": rep.get("converged"),
                   "status": rep.get("status")},
        "deviations": deviations,
        "efficiency": {
            "finalize_elapsed_s": round(stage_s, 2) if stage_s is not None else None,
            "requests": meta.get("requests"),
            "tokens": meta.get("tokens"),
            "wall_s": meta.get("wall_s") or meta.get("elapsed_s"),
            "meta_present": bool(meta),
        },
    }


def _clamp(v):
    return max(0.0, min(100.0, v))


def score_metrics(m):
    """Pre-registered automated rubric: 85 points (blind visual 15 manual)."""
    # 1) Format / template fit (20): lint 60%, render violations/status 25%, template fidelity 15%
    lint_ratio = m["lint"].get("ratio")
    s_lint = 100.0 * lint_ratio if lint_ratio is not None else 0.0
    r = m["render"]
    s_render = 100.0
    if r.get("status") != "rendered":
        s_render -= 55.0
    s_render -= min(100.0, 25.0 * r.get("violations", 0))
    if r.get("page_count_match") is False:
        s_render -= 20.0
    s_render = _clamp(s_render)
    # template fidelity: validated template applied + native tables retained
    tpl_ok = 100.0
    if m["status"] == "success" and m["deliverable"]["deck_exists"]:
        tpl_ok = 100.0
    else:
        tpl_ok = 45.0 if m["deliverable"]["deck_exists"] else 0.0
    if m["deliverable"]["tables"] and m["deliverable"]["native_tables"] < m["deliverable"]["tables"]:
        tpl_ok -= 20.0
    s_format = 0.60 * s_lint + 0.25 * s_render + 0.15 * _clamp(tpl_ok)

    # 2) Content completeness / evidence traceability (25)
    ev = m["evidence"]
    if ev["checks_total"]:
        ev_check_ratio = ev["checks_true"] / float(ev["checks_total"])
    else:
        ev_check_ratio = 0.0
    loc_ratio = ev.get("page_located_ratio")
    if loc_ratio is None:
        loc_ratio = 0.0
    num = ev.get("numbers_checked", 0)
    mm = ev.get("numbers_mismatched", 0)
    num_ok = 1.0 if num == 0 else max(0.0, 1.0 - (mm / float(num)))
    warn_pen = min(30.0, 6.0 * ev.get("warnings", 0) + 4.0 * ev.get("issues_count", 0))
    s_content = _clamp(100.0 * (0.40 * ev_check_ratio + 0.35 * loc_ratio + 0.25 * num_ok) - warn_pen)

    # 3) Deliverable quality / editability (15)
    d = m["deliverable"]
    s_del = 0.0
    if d["deck_exists"]:
        s_del += 55.0
    if d["pdf_exists"]:
        s_del += 15.0
    if d["deck_bytes"]:
        s_del += 10.0
    if d["figures"]:
        s_del += 10.0
    if d["native_tables"]:
        s_del += 10.0
    if m["slide_count"] == m["target_slides"] and m["target_slides"]:
        s_del += 10.0
    s_del = _clamp(s_del)

    # 4) Reliability / experience (15)
    s_rel = 0.0
    if m["status"] == "success":
        s_rel += 35.0
    elif m["deliverable"]["deck_exists"]:
        s_rel += 15.0
    if m["uncertainty_count"] == 0:
        s_rel += 20.0
    if m["repair"].get("converged") is True:
        s_rel += 15.0
    if r.get("page_count_match") is True:
        s_rel += 15.0
    if r.get("violations", 0) == 0 and r.get("status") == "rendered":
        s_rel += 15.0
    s_rel = _clamp(s_rel)

    # 5) Efficiency & manual rework proxy (10)
    s_eff = 100.0
    s_eff -= 25.0 * m["repair"].get("actions", 0)
    s_eff -= 30.0 * m["uncertainty_count"]
    s_eff -= 8.0 * m["deviations"]
    if r.get("status") != "rendered":
        s_eff -= 25.0
    s_eff = _clamp(s_eff)

    parts = {
        "format_template": round(s_format / 100.0 * WEIGHTS["format_template"], 2),
        "content_evidence": round(s_content / 100.0 * WEIGHTS["content_evidence"], 2),
        "deliverable": round(s_del / 100.0 * WEIGHTS["deliverable"], 2),
        "reliability": round(s_rel / 100.0 * WEIGHTS["reliability"], 2),
        "efficiency_rework": round(s_eff / 100.0 * WEIGHTS["efficiency_rework"], 2),
    }
    total = round(sum(parts.values()), 2)
    return {
        "rubric_version": RUBRIC_VERSION,
        "automated_total": total,
        "automated_max": AUTOMATED_TOTAL,
        "blind_visual_pending_max": 15,
        "dimension_scores": parts,
        "dimension_pct": {
            "format_template": round(s_format, 1),
            "content_evidence": round(s_content, 1),
            "deliverable": round(s_del, 1),
            "reliability": round(s_rel, 1),
            "efficiency_rework": round(s_eff, 1),
        },
        "weights": WEIGHTS,
    }


def _median_iqr(vals):
    vals = [v for v in vals if v is not None]
    if not vals:
        return None
    if len(vals) == 1:
        return {"median": round(vals[0], 3), "iqr": 0.0, "n": 1, "values": [round(vals[0], 3)]}
    vals_s = sorted(vals)
    med = statistics.median(vals_s)
    q = statistics.quantiles(vals_s, n=4) if len(vals_s) >= 3 else None
    if q:
        iqr = q[2] - q[0]
    else:
        iqr = (vals_s[-1] - vals_s[0]) / 2.0
    return {"median": round(med, 3), "iqr": round(iqr, 3), "n": len(vals_s),
            "values": [round(v, 3) for v in vals_s]}


def compare(base_dirs, skill_dirs, case_name="", notes=""):
    run_base = []
    run_skill = []
    for d in base_dirs:
        m = extract_metrics(d)
        run_base.append({"metrics": m, "score": score_metrics(m)})
    for d in skill_dirs:
        m = extract_metrics(d)
        run_skill.append({"metrics": m, "score": score_metrics(m)})
    summary = {}
    for label, runs in (("base", run_base), ("skill", run_skill)):
        if not runs:
            continue
        summary[label] = {
            "runs": len(runs),
            "automated_total": _median_iqr([r["score"]["automated_total"] for r in runs]),
            "dimensions": {
                k: _median_iqr([r["score"]["dimension_pct"][k] for r in runs])
                for k in WEIGHTS
            },
        }
    delta = None
    if "base" in summary and "skill" in summary:
        b = summary["base"]["automated_total"]["median"]
        s = summary["skill"]["automated_total"]["median"]
        delta = {"automated_total": round(s - b, 2),
                 "relative_pct": round((s - b) / b * 100.0, 1) if b else None}
    return {
        "kind": "paired-agent-comparison",
        "rubric_version": RUBRIC_VERSION,
        "case": case_name,
        "notes": notes,
        "protocol": "Same model, same tools, same request/time/token budget; >=3 independent repeats; "
                    "blind visual review (15 pts) scored separately by a reviewer who cannot see labels.",
        "automated_max": AUTOMATED_TOTAL,
        "blind_visual_pending_max": 15,
        "summary": summary,
        "delta_skill_minus_base": delta,
        "base_runs": run_base,
        "skill_runs": run_skill,
    }


def to_markdown(rep):
    lines = []
    lines.append("# Paired Agent Comparison")
    lines.append("")
    if rep.get("case"):
        lines.append("- Case: `%s`" % rep["case"])
    lines.append("- Rubric: v%s; automated %s pts + blind visual 15 pts (manual)." %
                 (rep.get("rubric_version"), rep.get("automated_max")))
    lines.append("- Protocol: %s" % rep.get("protocol"))
    if rep.get("notes"):
        lines.append("- Notes: %s" % rep["notes"])
    lines.append("")
    lines.append("## Summary (median [IQR] of automated subtotal, max 85)")
    lines.append("")
    lines.append("| Arm | n | Automated | Format /20 | Content /25 | Deliverable /15 | Reliability /15 | Efficiency /10 |")
    lines.append("|---|---:|---:|---:|---:|---:|---:|---:|")
    for arm in ("base", "skill"):
        s = (rep.get("summary") or {}).get(arm)
        if not s:
            continue
        d = s["dimensions"]
        def fmt(x, mx):
            if not x:
                return "n/a"
            v = x["median"] / 100.0 * mx
            return "%.1f [%.1f]" % (v, x["iqr"] / 100.0 * mx)
        lines.append("| %s | %d | %s | %s | %s | %s | %s | %s |" % (
            arm, s["runs"],
            "%.1f [%.1f]" % (s["automated_total"]["median"], s["automated_total"]["iqr"]),
            fmt(d["format_template"], 20), fmt(d["content_evidence"], 25),
            fmt(d["deliverable"], 15), fmt(d["reliability"], 15), fmt(d["efficiency_rework"], 10)))
    if rep.get("delta_skill_minus_base"):
        d = rep["delta_skill_minus_base"]
        lines.append("")
        lines.append("Delta (Skill - base), median automated: **%+.2f** pts (%s%%)." % (
            d["automated_total"], d.get("relative_pct")))
    lines.append("")
    lines.append("## Per-run metrics")
    lines.append("")
    lines.append("| Arm | Run | Status | Slides | Lint | Viol. | PDF | Evidence loc | Repair actions | Auto |")
    lines.append("|---|---|---:|---:|---:|---:|---:|---:|---:|---:|")
    for arm, key in (("base", "base_runs"), ("skill", "skill_runs")):
        for i, r in enumerate(rep.get(key) or [], 1):
            m = r["metrics"]
            loc = m["evidence"].get("page_located_ratio")
            lines.append("| %s | %d | %s | %s | %s/%s | %s | %s | %s | %s | %.1f |" % (
                arm, i, m.get("status"), m.get("slide_count"),
                m["lint"].get("passed"), m["lint"].get("total"),
                m["render"].get("violations"),
                "yes" if m["deliverable"].get("pdf_exists") else "no",
                ("%.2f" % loc) if loc is not None else "n/a",
                m["repair"].get("actions"), r["score"]["automated_total"]))
    lines.append("")
    lines.append("Blind visual review (15 pts): pending manual scoring; do not fold it into the automated subtotal "
                 "without recording reviewer ID and scores for each repeat.")
    lines.append("")
    return "\n".join(lines)


def selftest():
    """Synthetic artifact selftest; clearly synthetic, never a real benchmark."""
    tmp = tempfile.mkdtemp(prefix="compare_agents_selftest_")
    def mk(name, **kw):
        d = os.path.join(tmp, name)
        os.makedirs(d, exist_ok=True)
        res = {"status": kw.get("status", "success"), "slide_count": 4,
               "target_slide_count": 4, "uncertainty": []}
        json.dump(res, open(os.path.join(d, "result.json"), "w", encoding="utf-8"))
        rend = {"status": kw.get("render_status", "rendered"), "render_engine": "soffice",
                "page_count_match": True, "violations": kw.get("violations", []), "issues": []}
        json.dump(rend, open(os.path.join(d, "render_report.json"), "w", encoding="utf-8"))
        checks = [{"id": "c%d" % i, "passed": True} for i in range(12)]
        json.dump({"checks": checks}, open(os.path.join(d, "consistency_report.json"), "w", encoding="utf-8"))
        ev = {"checks": {"page_level_sources": True, "talk_logic": True},
              "src_summary": {"claims": 10, "with_page_locator": kw.get("loc", 10),
                              "numbers_checked": 5, "numbers_mismatched": kw.get("mm", 0)},
              "evidence_warnings": []}
        json.dump(ev, open(os.path.join(d, "evidence_map.json"), "w", encoding="utf-8"))
        build = {"slides": [{"table": {"native": True}, "figures": [{"file": "f.png"}], "deviations": []}]}
        json.dump(build, open(os.path.join(d, "build_log.json"), "w", encoding="utf-8"))
        json.dump({"rounds": [{"actions": kw.get("actions", [])}], "converged": True, "status": "converged"},
                  open(os.path.join(d, "repair_log.json"), "w", encoding="utf-8"))
        open(os.path.join(d, "deck.pptx"), "wb").write(b"PK")
        open(os.path.join(d, "deck.pdf"), "wb").write(b"%PDF")
        return d
    b = mk("base", loc=8, mm=2)
    s = mk("skill", loc=10, mm=0)
    rep = compare([b], [s], case_name="synthetic-selftest", notes="SYNTHETIC artifacts for harness selftest only")
    assert rep["summary"]["base"]["automated_total"]["median"] < rep["summary"]["skill"]["automated_total"]["median"]
    assert "SYNTHETIC" in rep["notes"]
    md = to_markdown(rep)
    assert "Paired Agent Comparison" in md
    print("SELFTEST_OK synthetic_base=%.2f synthetic_skill=%.2f" % (
        rep["summary"]["base"]["automated_total"]["median"],
        rep["summary"]["skill"]["automated_total"]["median"]))
    return 0


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--base", nargs="+", help="one or more base-Agent run directories")
    ap.add_argument("--skill", nargs="+", help="one or more Skill-Agent run directories")
    ap.add_argument("--case", default="", help="case label")
    ap.add_argument("--notes", default="", help="protocol notes")
    ap.add_argument("--out", default="", help="JSON report path")
    ap.add_argument("--markdown", default="", help="Markdown report path")
    ap.add_argument("--selftest", action="store_true")
    args = ap.parse_args(argv)
    if args.selftest:
        return selftest()
    if not args.base or not args.skill:
        ap.error("--base and --skill are required (or use --selftest)")
    rep = compare(args.base, args.skill, args.case, args.notes)
    if args.out:
        os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
        json.dump(rep, open(args.out, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
    if args.markdown:
        os.makedirs(os.path.dirname(os.path.abspath(args.markdown)), exist_ok=True)
        open(args.markdown, "w", encoding="utf-8").write(to_markdown(rep))
    if not args.out and not args.markdown:
        print(json.dumps(rep, ensure_ascii=False, indent=2))
    else:
        print(json.dumps({"status": "ok", "out": args.out, "markdown": args.markdown,
                          "delta": rep.get("delta_skill_minus_base")}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
