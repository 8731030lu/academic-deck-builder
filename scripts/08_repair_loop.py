# -*- coding: utf-8 -*-
"""v3 automatic repair loop: render-measured violations -> spec fix -> rebuild.

Usage:
  python3 08_repair_loop.py <spec.json> <template.pptx> <out.pptx> <WORKDIR>
                            [--outdir DIR] [--max-rounds 2] [--max-slides N]

State machine (recorded per round in repair_log.json):
  R1-SHRINK   body text violates/margin-overflows and sizes above floor
              -> per-slide body_sizes lowered by 2pt (never below 14/12/12)
  R2-COMPACT  at the normal floor AND at the hard slide-count ceiling: allow a
              compact body floor (11/10/10pt) for that slide before giving up;
              content is preserved, only typography is tightened
  R3-SPLIT    still violating at the floor with >1 bullet (or overflow_remains)
              -> split bullets in half into two slides (order preserved,
                 second title gets '（续）', figure stays with the first part)
  R-UNRESOLVED single bullet at the compact floor still violates, or the hard
              slide-count ceiling (--max-slides / case.json slide_count) would
              be exceeded -> recorded honestly, no silent pass and no page-count
              violation
  Non-layout violations (text_missing / empty_page / image_out_of_page) do not
  trigger text shrink or splitting; they stop the loop as unresolved.
Skips repair when the renderer is unavailable (report stays honest).
Intermediate rounds call 05 with --no-previews to save time; one final 05 call
with --pdf refreshes the report and previews once.
Writes WORKDIR/repair_log.json + WORKDIR/deck_spec.repaired.json.
"""
import copy
import os
import subprocess
import sys

_THIS = os.path.dirname(os.path.abspath(__file__))
if _THIS not in sys.path:
    sys.path.insert(0, _THIS)

from common import load_json, save_json  # noqa: E402
from layout_planner import COMPACT_BODY_FLOORS  # noqa: E402

SPEC = sys.argv[1]
TEMPLATE = sys.argv[2]
OUT_PPTX = sys.argv[3]
WORKDIR = sys.argv[4] if len(sys.argv) > 4 else "/app/work"
args = sys.argv[5:]


def _opt(name, default=None):
    if name in args:
        i = args.index(name)
        if i + 1 < len(args):
            return args[i + 1]
    return default


OUTDIR = _opt("--outdir") or os.path.dirname(os.path.abspath(OUT_PPTX)) or WORKDIR
MAX_ROUNDS = int(_opt("--max-rounds", "2"))


def _max_slides_from_case():
    env_v = os.environ.get("CASE_MAX_SLIDES")
    if env_v and str(env_v).isdigit():
        return int(env_v)
    for p in (os.environ.get("CASE_PATH"), os.path.join(WORKDIR, "case.json")):
        if p and os.path.exists(p):
            c = load_json(p, {}) or {}
            n = c.get("slide_count")
            if n is None and isinstance(c.get("constraints"), dict):
                n = c["constraints"].get("slide_count")
            if isinstance(n, int) and n > 0:
                return n
            try:
                if n is not None and str(n).isdigit():
                    return int(n)
            except Exception:
                pass
    return None


MAX_SLIDES = _opt("--max-slides")
MAX_SLIDES = int(MAX_SLIDES) if (MAX_SLIDES and str(MAX_SLIDES).isdigit()) else _max_slides_from_case()
FLOORS = [14, 12, 12]
OVERFLOW_TYPES = {"body_box_overflow", "text_out_of_page", "text_in_margin"}
os.makedirs(WORKDIR, exist_ok=True)

orig_spec = load_json(SPEC, {}) or {}
if not orig_spec.get("slides"):
    print("REPAIR_FAIL empty spec")
    sys.exit(2)
spec = copy.deepcopy(orig_spec)


def _run(script, argv, extra_env=None):
    env = os.environ.copy()
    env["WORK_DIR"] = WORKDIR
    if extra_env:
        env.update(extra_env)
    cmd = [sys.executable, os.path.join(_THIS, script)] + argv
    p = subprocess.run(cmd, capture_output=True, text=True, env=env)
    return p.returncode, (p.stdout or "") + (p.stderr or "")


def _renumber(spec_obj):
    for i, s in enumerate(spec_obj["slides"], start=1):
        s["id"] = i


repair_log = {
    "schema_version": "2.0",
    "spec_in": SPEC,
    "out_pptx": OUT_PPTX,
    "max_rounds": MAX_ROUNDS,
    "max_slides": MAX_SLIDES,
    "rounds": [],
    "converged": False,
    "status": "pending",
}

for rnd in range(MAX_ROUNDS + 1):
    rspec_path = os.path.join(WORKDIR, "deck_spec_round%d.json" % rnd)
    save_json(rspec_path, spec)
    code_b, out_b = _run("04_deck_build.py", [rspec_path, TEMPLATE, OUT_PPTX, WORKDIR])
    if code_b != 0:
        repair_log["rounds"].append({
            "round": rnd, "built": False, "render_status": None,
            "violations": [], "overflow_slides": [], "actions": [],
            "note": "04_deck_build failed: %s" % (out_b or "")[-400:],
        })
        repair_log["status"] = "build_failed"
        break
    build_log = load_json(os.path.join(WORKDIR, "build_log.json"), {}) or {}
    code_r, out_r = _run("05_render_check.py",
                         [OUT_PPTX, OUTDIR, "--workdir", WORKDIR, "--no-previews"])
    rrep = load_json(os.path.join(OUTDIR, "render_report.json"), {}) or {}

    violations = rrep.get("violations", [])
    overflows_raw = [s.get("id") for s in build_log.get("slides", []) if (s.get("fit") or {}).get("overflow")]
    status = rrep.get("status")
    spec_ids = [s.get("id", i + 1) for i, s in enumerate(spec.get("slides", []))]
    # violation.page is the physical slide order; map it to the spec id.
    overflow_pages = set()
    for v in violations:
        if v.get("type") in OVERFLOW_TYPES and v.get("page"):
            p = int(v["page"])
            sid = spec_ids[p - 1] if 1 <= p <= len(spec_ids) else p
            overflow_pages.add(sid)
    overflow_slides = set(overflows_raw)
    non_layout_violations = [v for v in violations if v.get("type") not in OVERFLOW_TYPES]
    round_rec = {
        "round": rnd,
        "built": True,
        "render_status": status,
        "violations": [{"page": v.get("page"), "type": v.get("type"), "detail": v.get("detail", "")[:160]}
                       for v in violations],
        "overflow_slides": sorted(overflow_slides),
        "overflow_type_slides": sorted(overflow_pages),
        "slide_count": len(spec.get("slides", [])),
        "actions": [],
    }
    if status != "rendered":
        round_rec["note"] = "renderer unavailable: cannot verify; repair stops honestly"
        repair_log["rounds"].append(round_rec)
        repair_log["status"] = "render_unavailable"
        break
    if not violations and not overflows_raw:
        round_rec["converged"] = True
        repair_log["rounds"].append(round_rec)
        repair_log["converged"] = True
        repair_log["status"] = "converged"
        break
    if not overflow_pages and not overflow_slides:
        # Only non-layout violations (text_missing, empty_page, ...): shrinking or
        # splitting cannot fix them and would corrupt an otherwise valid spec.
        round_rec["note"] = "non-layout violations only: %s" % sorted(
            set(v.get("type") for v in non_layout_violations))
        repair_log["rounds"].append(round_rec)
        repair_log["status"] = "unresolved"
        break
    if rnd == MAX_ROUNDS:
        round_rec["converged"] = False
        round_rec["note"] = "max rounds reached with remaining violations"
        repair_log["rounds"].append(round_rec)
        repair_log["status"] = "unresolved"
        break

    # ---- compute actions for next round ----
    pages = sorted(set(overflow_pages) | overflow_slides)
    new_slides = []
    changed = False
    for idx, s in enumerate(spec["slides"]):
        sid = s.get("id", idx + 1)
        if sid not in pages:
            new_slides.append(s)
            continue
        bl = next((b for b in build_log.get("slides", []) if b.get("id") == sid), {}) or {}
        sizes = (bl.get("fit") or {}).get("sizes") or s.get("body_sizes") or [18, 16, 14]
        bullets = s.get("bullets") or []
        at_max = MAX_SLIDES is not None and len(spec["slides"]) + 1 > MAX_SLIDES
        sl_floors = COMPACT_BODY_FLOORS if s.get("compact") else FLOORS
        can_shrink = any(int(sizes[i]) > sl_floors[min(i, len(sl_floors) - 1)] for i in range(len(sizes)))
        if can_shrink and bullets:
            new_sizes = [max(sl_floors[min(i, len(sl_floors) - 1)], int(sizes[i]) - 2) for i in range(len(sizes))]
            s2 = copy.deepcopy(s)
            s2["body_sizes"] = new_sizes
            new_slides.append(s2)
            changed = True
            round_rec["actions"].append({"rule": "R1-SHRINK", "slide": sid,
                                         "before": sizes, "after": new_sizes,
                                         "compact": bool(s.get("compact"))})
        elif bullets and at_max and not s.get("compact"):
            # Never drop content and never exceed the ceiling: tighten typography
            # to the compact floor first, then mark unresolved if still overflowing.
            s2 = copy.deepcopy(s)
            s2["compact"] = True
            new_slides.append(s2)
            changed = True
            round_rec["actions"].append({"rule": "R2-COMPACT", "slide": sid,
                                         "reason": "max_slides_reached; allow body floor 11/10/10pt",
                                         "before": sizes})
        elif len(bullets) > 1:
            if at_max:
                round_rec["actions"].append({
                    "rule": "R-UNRESOLVED", "slide": sid,
                    "reason": "max_slides_reached (slide_count=%d); split would violate hard limit" % MAX_SLIDES})
                new_slides.append(s)
                continue
            k = (len(bullets) + 1) // 2
            a = copy.deepcopy(s)
            b = copy.deepcopy(s)
            a["bullets"] = bullets[:k]
            b["bullets"] = bullets[k:]
            base_title = s.get("title") or ""
            base = base_title[:-3] if base_title.endswith("（续）") else base_title
            b["title"] = base + "（续）"
            a["title"] = base_title
            b.pop("figure", None)
            b.pop("figures", None)
            b.pop("layout", None)
            b["layout"] = None
            a.pop("layout", None)
            a["layout"] = None
            new_slides.extend([a, b])
            changed = True
            round_rec["actions"].append({"rule": "R3-SPLIT", "slide": sid,
                                         "bullets": "%d -> %d + %d" % (len(bullets), k, len(bullets) - k),
                                         "second_title": b["title"]})
        elif bullets:
            round_rec["actions"].append({"rule": "R-UNRESOLVED", "slide": sid,
                                         "reason": "single bullet still violates at floor"})
            new_slides.append(s)
        else:
            round_rec["actions"].append({"rule": "R-UNRESOLVED", "slide": sid,
                                         "reason": "no bullets to shrink/split"})
            new_slides.append(s)
    spec["slides"] = new_slides
    _renumber(spec)
    round_rec["slide_count_after"] = len(spec["slides"])
    repair_log["rounds"].append(round_rec)
    if not changed:
        round_rec["note"] = "no spec-changing automatic action left; stopping unresolved"
        repair_log["status"] = "unresolved"
        break

repair_log["final_slide_count"] = len(spec.get("slides", []))
repair_log["final_spec"] = os.path.join(WORKDIR, "deck_spec.repaired.json")
save_json(os.path.join(WORKDIR, "deck_spec.repaired.json"), spec)

# ---- one final report with previews refreshed from the last PDF ------------
pdf_path = os.path.join(OUTDIR, "deck.pdf")
if repair_log["status"] in ("converged", "unresolved") and os.path.exists(OUT_PPTX) and os.path.exists(pdf_path):
    _run("05_render_check.py", [OUT_PPTX, OUTDIR, "--workdir", WORKDIR, "--pdf", pdf_path])
    repair_log["final_report_refreshed"] = True

out = save_json(os.path.join(WORKDIR, "repair_log.json"), repair_log)
print("REPAIR_%s %s" % (repair_log["status"].upper(), out))
print("  rounds=%d final_slides=%d converged=%s max_slides=%s" % (
    len(repair_log["rounds"]), repair_log["final_slide_count"], repair_log["converged"], MAX_SLIDES))
for r in repair_log["rounds"]:
    print("  round %d: violations=%d actions=%s" % (r["round"], len(r["violations"]),
                                                    [a.get("rule") for a in r["actions"]]))
sys.exit(0)
