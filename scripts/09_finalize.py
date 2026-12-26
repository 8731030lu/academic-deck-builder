# -*- coding: utf-8 -*-
"""v3 one-command finalizer: run the deterministic phases end-to-end, copy all
artifacts into OUTDIR, enforce case constraints and write result.json.

Usage:
  python3 09_finalize.py <case.json> <deck_spec.json> <template.pptx> <OUTDIR> <WORKDIR>
                         [--max-rounds 2] [--no-repair] [--no-previews]

Phases run here (each script stays independently callable):
  layout_metrics -> layout_planner -> 08_repair_loop (04+05, bounded)
  -> 05_render_check (final PDF previews) -> 07_consistency_lint
  -> 06_evidence_map -> artifact copy -> result.json

Contract handling:
  - all case.json output_contract keys are copied to the top level of result.json;
    `slide_count` is filled with the measured final slide count;
  - `case.json` slide_count is passed to 08 as the hard --max-slides ceiling,
    so automatic repair never adds pages beyond the case budget;
  - status is `success` only when the deck exists, renders with zero violations,
    repair converged, lint passed, evidence checks have no issues and the slide
    count matches; otherwise `partial`/`failed` with the reasons in uncertainty.
"""
import json
import os
import shutil
import subprocess
import sys
import time

_THIS = os.path.dirname(os.path.abspath(__file__))
if _THIS not in sys.path:
    sys.path.insert(0, _THIS)

from common import load_json, save_json  # noqa: E402

if len(sys.argv) < 6:
    print("Usage: python3 09_finalize.py <case.json> <deck_spec.json> <template.pptx> "
          "<OUTDIR> <WORKDIR> [--max-rounds 2] [--no-repair] [--no-previews]")
    sys.exit(2)

CASE = sys.argv[1]
SPEC = sys.argv[2]
TEMPLATE = sys.argv[3]
OUTDIR = sys.argv[4]
WORKDIR = sys.argv[5]
args = sys.argv[6:]


def _opt(name, default=None):
    if name in args:
        i = args.index(name)
        if i + 1 < len(args):
            return args[i + 1]
    return default


NO_REPAIR = "--no-repair" in args
NO_PREVIEWS = "--no-previews" in args
MAX_ROUNDS = 0 if NO_REPAIR else int(_opt("--max-rounds", "2"))
os.makedirs(OUTDIR, exist_ok=True)
os.makedirs(WORKDIR, exist_ok=True)
os.environ["WORK_DIR"] = WORKDIR
os.environ["CASE_PATH"] = CASE

case = load_json(CASE, {}) or {}
if os.path.exists(CASE):
    try:
        shutil.copyfile(CASE, os.path.join(WORKDIR, "case.json"))
    except Exception:
        pass
target_slides = case.get("slide_count")
if target_slides is None and isinstance(case.get("constraints"), dict):
    target_slides = case["constraints"].get("slide_count")
if target_slides is not None:
    try:
        target_slides = int(target_slides)
    except Exception:
        target_slides = None

t0 = time.time()
stages = []


def _run(name, script, argv, env_extra=None):
    env = os.environ.copy()
    env["WORK_DIR"] = WORKDIR
    if env_extra:
        env.update(env_extra)
    ts = time.time()
    try:
        p = subprocess.run([sys.executable, os.path.join(_THIS, script)] + argv,
                           capture_output=True, text=True, env=env)
        code = p.returncode
        out = (p.stdout or "") + (p.stderr or "")
    except Exception as e:  # noqa: BLE001
        code, out = 1, "run error: %r" % (e,)
    stages.append({"stage": name, "code": code, "elapsed_s": round(time.time() - ts, 2),
                   "ok": code == 0, "tail": out[-400:]})
    return code, out


# ---- deterministic planning + build/render/repair --------------------------
_run("metrics", "layout_metrics.py", [SPEC, os.path.join(WORKDIR, "metrics_report.json"),
                                      os.path.join(WORKDIR, "template_report.json")])
_run("planner", "layout_planner.py", [SPEC, os.path.join(WORKDIR, "template_report.json"),
                                      os.path.join(WORKDIR, "layout_plan.json")])
repair_args = [SPEC, TEMPLATE, os.path.join(OUTDIR, "deck.pptx"), WORKDIR,
               "--outdir", OUTDIR, "--max-rounds", str(MAX_ROUNDS)]
if target_slides:
    repair_args += ["--max-slides", str(target_slides)]
_run("repair_loop", "08_repair_loop.py", repair_args)

DECK = os.path.join(OUTDIR, "deck.pptx")
PDF = os.path.join(OUTDIR, "deck.pdf")
repair_log = load_json(os.path.join(WORKDIR, "repair_log.json"), {}) or {}
repaired_spec = os.path.join(WORKDIR, "deck_spec.repaired.json")
final_spec = repaired_spec if os.path.exists(repaired_spec) else SPEC

# final render report + previews (reuse the last PDF if it exists)
if os.path.exists(DECK):
    fin_args = [DECK, OUTDIR, "--workdir", WORKDIR]
    if os.path.exists(PDF):
        fin_args += ["--pdf", PDF]
    if NO_PREVIEWS:
        fin_args += ["--no-previews"]
    _run("render_final", "05_render_check.py", fin_args)

# ---- lint + evidence map ----------------------------------------------------
_run("lint", "07_consistency_lint.py",
     [DECK, WORKDIR, os.path.join(WORKDIR, "template_report.json")])
# Refresh OUTDIR copy before 06 reads it; a stale report from an earlier run
# must not contaminate the evidence map.
try:
    shutil.copyfile(os.path.join(WORKDIR, "consistency_report.json"),
                    os.path.join(OUTDIR, "consistency_report.json"))
except Exception:
    pass
ev_args = [os.path.join(WORKDIR, "mainline.json"), final_spec,
           os.path.join(WORKDIR, "build_log.json"), os.path.join(OUTDIR, "render_report.json"),
           os.path.join(OUTDIR, "evidence_map.json")]
if os.path.exists(os.path.join(WORKDIR, "pdf_report.json")):
    ev_args.append(os.path.join(WORKDIR, "pdf_report.json"))
_run("evidence", "06_evidence_map.py", ev_args)

# ---- copy intermediate artifacts into OUTDIR --------------------------------
copy_files = ["mainline.json", "env_report.json", "pdf_report.json", "template_report.json",
              "metrics_report.json", "layout_plan.json", "build_log.json", "repair_log.json",
              "consistency_report.json", "deck_spec.repaired.json", "spec_preflight_report.json",
              "adapt_map.json", "deck_spec.adapted.json"]
copied = []
for fn in copy_files:
    src = os.path.join(WORKDIR, fn)
    if os.path.exists(src):
        try:
            shutil.copyfile(src, os.path.join(OUTDIR, fn))
            copied.append(fn)
        except Exception:
            pass
try:
    shutil.copyfile(final_spec, os.path.join(OUTDIR, "deck_spec.json"))
    copied.append("deck_spec.json")
    if os.path.abspath(final_spec) != os.path.abspath(SPEC) and os.path.exists(SPEC):
        shutil.copyfile(SPEC, os.path.join(OUTDIR, "deck_spec.original.json"))
        copied.append("deck_spec.original.json")
except Exception:
    pass

# ---- assemble result.json ---------------------------------------------------
build_log = load_json(os.path.join(WORKDIR, "build_log.json"), {}) or {}
rrep = load_json(os.path.join(OUTDIR, "render_report.json"), {}) or {}
cons = load_json(os.path.join(WORKDIR, "consistency_report.json"), {}) or {}
ev = load_json(os.path.join(OUTDIR, "evidence_map.json"), {}) or {}
final_spec_obj = load_json(final_spec, {}) or {}

slides = rrep.get("page_count_pptx")
if slides is None and os.path.exists(DECK):
    try:
        from pptx import Presentation
        slides = len(Presentation(DECK).slides)
    except Exception:
        slides = len(final_spec_obj.get("slides") or [])
slides = int(slides or 0)

figures_used = []
for s in final_spec_obj.get("slides") or []:
    for f in ([s.get("figure")] if s.get("figure") else []) + list(s.get("figures") or []):
        if isinstance(f, dict) and f.get("ref") and f["ref"] not in figures_used:
            figures_used.append(f["ref"])

deviations = []
for s in build_log.get("slides") or []:
    for d in s.get("deviations") or []:
        deviations.append("slide %s: %s" % (s.get("id"), d))
for fs in build_log.get("font_substitutions") or []:
    deviations.append("font %s: %s -> %s (%s)" % (
        fs.get("kind"), fs.get("requested"), fs.get("used"), fs.get("reason")))

lint_summary = cons.get("summary") or {}
lint_failed_ids = [c.get("id") for c in (cons.get("checks") or []) if not c.get("passed")]
ev_issues = ((ev.get("checks") or {}).get("issues")) or []
ev_warnings = ((ev.get("checks") or {}).get("warnings")) or []
render_violations = rrep.get("violations") or []
repair_status = repair_log.get("status") or "unknown"

issues_unc = []
if not case:
    issues_unc.append("case.json missing or unreadable")
if slides <= 0 or not os.path.exists(DECK):
    issues_unc.append("deck.pptx missing or has no slides")
if rrep.get("status") != "rendered":
    issues_unc.append("render status=%s issues=%s" % (rrep.get("status"), (rrep.get("issues") or [])[:3]))
else:
    if render_violations:
        issues_unc.append("render violations: %d (%s)" % (
            len(render_violations),
            sorted(set(v.get("type") for v in render_violations))))
    if rrep.get("page_count_match") is not True:
        issues_unc.append("pptx/PDF page count mismatch: %s vs %s" % (
            rrep.get("page_count_pptx"), rrep.get("page_count_pdf")))
if repair_status not in ("converged",):
    issues_unc.append("repair status=%s" % repair_status)
if lint_failed_ids:
    issues_unc.append("consistency lint failed: %s" % lint_failed_ids)
if ev_issues:
    issues_unc.append("evidence issues: %d (%s)" % (len(ev_issues), ev_issues[:3]))
if target_slides is not None and slides != target_slides:
    issues_unc.append("slide_count target %s != actual %s" % (target_slides, slides))
if build_log.get("inheritance") is False:
    issues_unc.append("template inheritance not preserved (backend=%s)" % build_log.get("backend"))
if not build_log:
    issues_unc.append("build_log missing")

if slides <= 0 or not os.path.exists(DECK):
    status = "failed"
elif not issues_unc:
    status = "success"
else:
    status = "partial"

change_log = ["v3.0.0 deterministic finalize: %d slides, backend=%s, inheritance=%s, render=%s/%s" % (
    slides, build_log.get("backend"), build_log.get("inheritance"), rrep.get("render_engine"),
    rrep.get("status"))]
if repair_log.get("rounds"):
    acts = []
    for r in repair_log.get("rounds") or []:
        for a in r.get("actions") or []:
            acts.append("r%s:%s slide %s" % (r.get("round"), a.get("rule"), a.get("slide")))
    if acts:
        change_log.append("repair actions: " + "; ".join(acts[:8]))
if deviations:
    change_log.append("recorded deviations/font substitutions: %d (see build_log.json)" % len(deviations))
if rrep.get("font_substitutions"):
    change_log.append("rendered font substitutions: %s" % rrep.get("font_substitutions")[:6])

collage = os.path.join(OUTDIR, "pages")
result = {
    "case_id": case.get("case_id") or final_spec_obj.get("meta", {}).get("case_id") or "unknown",
    "status": status,
    "inputs": {
        "case": CASE,
        "paper": case.get("paper"),
        "template": TEMPLATE,
        "figures_dir": case.get("figures_dir"),
    },
    "outputs": {
        "deck_pptx": DECK,
        "deck_pdf": PDF,
        "previews": (collage + os.sep) if os.path.isdir(collage) else None,
        "evidence_map": os.path.join(OUTDIR, "evidence_map.json"),
        "render_report": os.path.join(OUTDIR, "render_report.json"),
        "build_log": os.path.join(OUTDIR, "build_log.json"),
        "consistency_report": os.path.join(OUTDIR, "consistency_report.json"),
        "repair_log": os.path.join(OUTDIR, "repair_log.json"),
        "mainline": os.path.join(OUTDIR, "mainline.json"),
        "deck_spec": os.path.join(OUTDIR, "deck_spec.json"),
    },
    "main_result": {
        "slides": slides,
        "slide_count_target": target_slides,
        "slide_count_ok": (slides == target_slides) if target_slides is not None else None,
        "template_inheritance": bool(build_log.get("inheritance")),
        "backend": build_log.get("backend"),
        "render_consistent": bool(rrep.get("status") == "rendered" and rrep.get("page_count_match")
                                  and not render_violations),
        "render_engine": rrep.get("render_engine"),
        "render_violations": len(render_violations),
        "repair_rounds": len(repair_log.get("rounds") or []),
        "repair_status": repair_status,
        "lint_passed": lint_summary.get("passed"),
        "lint_total": lint_summary.get("total"),
        "lint_failed": lint_failed_ids,
        "evidence_issues": len(ev_issues),
        "evidence_warnings": len(ev_warnings),
        "evidence_warning_details": ev_warnings[:10],
        "source_checks": ev.get("src_checks"),
        "figures_used": figures_used,
        "adapted": bool((final_spec_obj.get("meta") or {}).get("adapted")),
        "adapt_map": os.path.join(OUTDIR, "adapt_map.json") if os.path.exists(os.path.join(OUTDIR, "adapt_map.json")) else None,
        "deviations": deviations,
        "artifacts_copied": copied,
        "elapsed_s": round(time.time() - t0, 2),
    },
    "uncertainty": issues_unc,
    "change_log": change_log,
}

# original output_contract fields must all exist at the top level
contract = case.get("output_contract") if isinstance(case.get("output_contract"), dict) else {}
for k, v in contract.items():
    if k == "slide_count":
        result[k] = slides
    elif k not in result:
        result[k] = v
    elif result[k] is None and v is not None:
        result[k] = v

save_json(os.path.join(OUTDIR, "result.json"), result)
stages_out = os.path.join(OUTDIR, "finalize_stages.json")
save_json(stages_out, {"stages": stages, "elapsed_s": round(time.time() - t0, 2),
                       "status": status})
print("FINALIZE_%s %s" % (status.upper(), os.path.join(OUTDIR, "result.json")))
print("  slides=%s target=%s lint=%s/%s violations=%d repair=%s evidence_issues=%d" % (
    slides, target_slides, lint_summary.get("passed"), lint_summary.get("total"),
    len(render_violations), repair_status, len(ev_issues)))
print("  stages=%s elapsed=%.1fs" % (
    ", ".join("%s:%s" % (s["stage"], "ok" if s["ok"] else "code%s" % s["code"]) for s in stages),
    time.time() - t0))
sys.exit(0)
