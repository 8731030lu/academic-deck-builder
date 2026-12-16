# -*- coding: utf-8 -*-
"""v2 automatic repair loop: render-measured violations -> spec fix -> rebuild.

Usage:
  python3 08_repair_loop.py <spec.json> <template.pptx> <out.pptx> <WORKDIR>
                            [--outdir DIR] [--max-rounds 2]

State machine (recorded per round in repair_log.json):
  R1-SHRINK   body text violates/margin-overflows and sizes above floor
              -> per-slide body_sizes lowered by 2pt (never below 14/12/12)
  R3-SPLIT    still violating at the floor with >1 bullet (or overflow_remains)
              -> split bullets in half into two slides (order preserved,
                 second title gets '（续）', figure stays with the first part)
  R-UNRESOLVED single bullet at the floor still violates -> recorded, no silent pass
Skips repair when the renderer is unavailable (report stays honest).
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
FLOORS = [14, 12, 12]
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


def _slide_by_id(spec_obj, sid):
    for idx, s in enumerate(spec_obj["slides"]):
        if s.get("id") == sid:
            return idx, s
    idx = sid - 1
    if 0 <= idx < len(spec_obj["slides"]):
        return idx, spec_obj["slides"][idx]
    return None, None


def _renumber(spec_obj):
    for i, s in enumerate(spec_obj["slides"], start=1):
        s["id"] = i


repair_log = {
    "schema_version": "2.0",
    "spec_in": SPEC,
    "out_pptx": OUT_PPTX,
    "max_rounds": MAX_ROUNDS,
    "rounds": [],
    "converged": False,
    "status": "pending",
}

for rnd in range(MAX_ROUNDS + 1):
    rspec_path = os.path.join(WORKDIR, "deck_spec_round%d.json" % rnd)
    save_json(rspec_path, spec)
    code_b, out_b = _run("04_deck_build.py", [rspec_path, TEMPLATE, OUT_PPTX, WORKDIR])
    build_log = load_json(os.path.join(WORKDIR, "build_log.json"), {}) or {}
    code_r, out_r = _run("05_render_check.py", [OUT_PPTX, OUTDIR, "--workdir", WORKDIR])
    rrep = load_json(os.path.join(OUTDIR, "render_report.json"), {}) or {}

    violations = rrep.get("violations", [])
    overflows = [s.get("id") for s in build_log.get("slides", []) if (s.get("fit") or {}).get("overflow")]
    status = rrep.get("status")
    round_rec = {
        "round": rnd,
        "built": code_b == 0,
        "render_status": status,
        "violations": [{"page": v.get("page"), "type": v.get("type"), "detail": v.get("detail", "")[:160]}
                       for v in violations],
        "overflow_slides": overflows,
        "actions": [],
    }
    if status != "rendered":
        round_rec["note"] = "renderer unavailable: cannot verify; repair stops honestly"
        repair_log["rounds"].append(round_rec)
        repair_log["status"] = "render_unavailable"
        break
    if not violations and not overflows:
        round_rec["converged"] = True
        repair_log["rounds"].append(round_rec)
        repair_log["converged"] = True
        repair_log["status"] = "converged"
        break
    if rnd == MAX_ROUNDS:
        round_rec["converged"] = False
        round_rec["note"] = "max rounds reached with remaining violations"
        repair_log["rounds"].append(round_rec)
        repair_log["status"] = "unresolved"
        break

    # ---- compute actions for next round ----
    pages = sorted(set([v.get("page") for v in violations if v.get("page")] + overflows))
    new_slides = []
    split_map = {}
    for idx, s in enumerate(spec["slides"]):
        sid = s.get("id", idx + 1)
        if sid not in pages:
            new_slides.append(s)
            continue
        bl = next((b for b in build_log.get("slides", []) if b.get("id") == sid), {}) or {}
        sizes = (bl.get("fit") or {}).get("sizes") or s.get("body_sizes") or [18, 16, 14]
        bullets = s.get("bullets") or []
        can_shrink = any(int(sizes[i]) > FLOORS[min(i, len(FLOORS) - 1)] for i in range(len(sizes)))
        if can_shrink and bullets:
            new_sizes = [max(FLOORS[min(i, len(FLOORS) - 1)], int(sizes[i]) - 2) for i in range(len(sizes))]
            s2 = copy.deepcopy(s)
            s2["body_sizes"] = new_sizes
            new_slides.append(s2)
            round_rec["actions"].append({"rule": "R1-SHRINK", "slide": sid,
                                         "before": sizes, "after": new_sizes})
        elif len(bullets) > 1:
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
            round_rec["actions"].append({"rule": "R3-SPLIT", "slide": sid,
                                         "bullets": "%d -> %d + %d" % (len(bullets), k, len(bullets) - k),
                                         "second_title": b["title"]})
        elif bullets:
            round_rec["actions"].append({"rule": "R-UNRESOLVED", "slide": sid,
                                         "reason": "single bullet still violates at floor"})
            new_slides.append(s)
        else:
            new_slides.append(s)
    spec["slides"] = new_slides
    _renumber(spec)
    round_rec["slide_count_after"] = len(spec["slides"])
    repair_log["rounds"].append(round_rec)

repair_log["final_slide_count"] = len(spec.get("slides", []))
repair_log["final_spec"] = os.path.join(WORKDIR, "deck_spec.repaired.json")
save_json(os.path.join(WORKDIR, "deck_spec.repaired.json"), spec)
out = save_json(os.path.join(WORKDIR, "repair_log.json"), repair_log)
print("REPAIR_%s %s" % (repair_log["status"].upper(), out))
print("  rounds=%d final_slides=%d converged=%s" % (
    len(repair_log["rounds"]), repair_log["final_slide_count"], repair_log["converged"]))
for r in repair_log["rounds"]:
    print("  round %d: violations=%d actions=%s" % (r["round"], len(r["violations"]),
                                                    [a.get("rule") for a in r["actions"]]))
sys.exit(0)
