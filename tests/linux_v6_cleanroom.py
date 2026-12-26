#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Linux clean-room validation for the v6 Skill package.

Runs the installed Skill in a platform-like layout with fresh input/work/output:
  normal: 01 -> 02 -> 03 -> spec_preflight -> 09 (real soffice)
  adapt:  01 -> 02 -> 03 -> 04b -> spec_preflight -> 09 (real soffice)
Uses only tests/assets and tests/fixtures; no network, no platform submission.
"""
import argparse
import json
import os
import shutil
import subprocess
import sys
import tempfile
import time

SKIP_DIRS = {".git", "tests", "__pycache__", "_bench", "_out", "_work",
             "work", "output", ".pytest_cache", "preflight_run"}
BINARY_EXTS = {".pyc", ".pyo", ".png", ".jpg", ".jpeg", ".gif", ".pdf", ".pptx",
               ".zip", ".exe", ".dll", ".so", ".bin"}


def load(path, default=None):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default


def save(path, obj):
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)


def copy_skill(src, dst):
    files = 0
    binaries = []
    for dp, dns, fns in os.walk(src):
        dns[:] = [d for d in dns if d not in SKIP_DIRS and not d.startswith(".")]
        for fn in fns:
            p = os.path.join(dp, fn)
            rel = os.path.relpath(p, src)
            if rel.split(os.sep)[0] in SKIP_DIRS:
                continue
            if os.path.splitext(fn)[1].lower() in BINARY_EXTS:
                binaries.append(rel)
                continue
            out = os.path.join(dst, rel)
            os.makedirs(os.path.dirname(out), exist_ok=True)
            shutil.copy2(p, out)
            files += 1
    return {"files": files, "binaries": binaries,
            "has_skill": os.path.exists(os.path.join(dst, "SKILL.md")),
            "has_scripts": os.path.isdir(os.path.join(dst, "scripts"))}


def replace_figs(obj, fig_map):
    if isinstance(obj, dict):
        for k, v in list(obj.items()):
            if k in ("file", "path") and isinstance(v, str):
                base = os.path.basename(v.replace("\\", "/"))
                if base in fig_map:
                    obj[k] = fig_map[base]
            else:
                replace_figs(v, fig_map)
    elif isinstance(obj, list):
        for v in obj:
            replace_figs(v, fig_map)


def run_step(script, args, cwd, env, timeout=600):
    t0 = time.time()
    p = subprocess.run([sys.executable, script] + args, cwd=cwd, env=env,
                       capture_output=True, timeout=timeout)
    out = (p.stdout or b"").decode("utf-8", "replace")
    err = (p.stderr or b"").decode("utf-8", "replace")
    return {"code": p.returncode, "elapsed_s": round(time.time() - t0, 2),
            "stdout_tail": out[-400:], "stderr_tail": err[-400:]}


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("--skill", required=True)
    ap.add_argument("--assets", required=True)
    ap.add_argument("--fixtures", required=True)
    ap.add_argument("--out", default="linux_v6_cleanroom.json")
    ap.add_argument("--workdir", default="")
    args = ap.parse_args(argv)

    root = os.path.abspath(args.workdir) if args.workdir else tempfile.mkdtemp(prefix="v6_cleanroom_")
    if args.workdir and os.path.isdir(root):
        shutil.rmtree(root)
    os.makedirs(root, exist_ok=True)
    skill_dir = os.path.join(root, "skills", "weekly-skill")
    pkg = copy_skill(os.path.abspath(args.skill), skill_dir)
    scripts = os.path.join(skill_dir, "scripts")
    assets = os.path.abspath(args.assets)
    fixtures = os.path.abspath(args.fixtures)

    env = dict(os.environ)
    env.pop("RENDER_HOOK", None)
    env.pop("SOFFICE_BIN", None)
    env.pop("WORK_DIR", None)
    env.pop("PYTHONPATH", None)
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONDONTWRITEBYTECODE"] = "1"
    env["PPTX_NO_PIP"] = "1"

    report = {"skill_source": os.path.abspath(args.skill), "package": pkg,
              "root": root, "cases": {}}

    # ---------- normal case ----------
    nroot = os.path.join(root, "normal")
    nin, nwork, nout = [os.path.join(nroot, x) for x in ("input", "work", "output")]
    for d in (nin, nwork, nout):
        os.makedirs(d, exist_ok=True)
    for fn in ("paper.pdf", "template.pptx", "fig1.png", "fig2.png"):
        p = os.path.join(assets, fn)
        if os.path.exists(p):
            shutil.copy2(p, os.path.join(nin, fn))
    fig_map = {fn: os.path.join(nin, fn) for fn in ("fig1.png", "fig2.png")
               if os.path.exists(os.path.join(nin, fn))}
    case = load(os.path.join(assets, "case.json"), {}) or {}
    case["paper"] = os.path.join(nin, "paper.pdf")
    case["template"] = os.path.join(nin, "template.pptx")
    case["figures_dir"] = nin
    case.setdefault("slide_count", 8)
    case.setdefault("output_contract", {"report_url": None, "slide_count": case["slide_count"]})
    if isinstance(case.get("output_contract"), dict):
        case["output_contract"].setdefault("report_url", None)
        case["output_contract"].setdefault("slide_count", case["slide_count"])
    ncase = os.path.join(nin, "case.json")
    save(ncase, case)
    for fn in ("mainline.json", "deck_spec.json"):
        obj = load(os.path.join(fixtures, fn), {}) or {}
        replace_figs(obj, fig_map)
        save(os.path.join(nwork, fn), obj)
    nspec = os.path.join(nwork, "deck_spec.json")
    steps = {}
    steps["01"] = run_step(os.path.join(scripts, "01_env_probe.py"), [nwork], root, env, 180)
    steps["02"] = run_step(os.path.join(scripts, "02_pdf_inventory.py"),
                           [case["paper"], nwork, "--no-previews"], root, env, 300)
    steps["03"] = run_step(os.path.join(scripts, "03_template_inspect.py"),
                           [case["template"], nwork], root, env, 180)
    if all(steps[k]["code"] == 0 for k in ("01", "02", "03")):
        steps["preflight"] = run_step(os.path.join(scripts, "spec_preflight.py"),
                                      [ncase, nspec, "--workdir", nwork], root, env, 180)
    if "preflight" in steps and steps["preflight"]["code"] == 0:
        steps["09"] = run_step(os.path.join(scripts, "09_finalize.py"),
                               [ncase, nspec, case["template"], nout, nwork], root, env, 600)
    nres = load(os.path.join(nout, "result.json"), {}) or {}
    nmr = nres.get("main_result") or {}
    nrep = load(os.path.join(nwork, "spec_preflight_report.json"), {}) or {}
    report["cases"]["normal"] = {
        "steps": steps,
        "preflight": {"status": nrep.get("status"), "counts": nrep.get("counts"),
                      "report_copied": os.path.exists(os.path.join(nout, "spec_preflight_report.json"))},
        "result": {"status": nres.get("status"), "slides": nres.get("slide_count"),
                   "lint_failed": nmr.get("lint_failed"), "violations": nmr.get("render_violations"),
                   "evidence": nmr.get("evidence_issues"), "uncertainty": nres.get("uncertainty")},
        "ok": bool(
            steps.get("01", {}).get("code") == 0 and steps.get("02", {}).get("code") == 0
            and steps.get("03", {}).get("code") == 0
            and steps.get("preflight", {}).get("code") == 0
            and steps.get("09", {}).get("code") == 0
            and nres.get("status") == "success"
            and nres.get("slide_count") == case.get("slide_count")
            and nmr.get("lint_failed") == [] and nmr.get("render_violations") == 0
            and nmr.get("evidence_issues") == 0
            and os.path.exists(os.path.join(nout, "spec_preflight_report.json"))
        ),
    }

    # ---------- existing-deck case ----------
    aroot = os.path.join(root, "adapt")
    ain, awork, aout = [os.path.join(aroot, x) for x in ("input", "work", "output")]
    for d in (ain, awork, aout):
        os.makedirs(d, exist_ok=True)
    for fn in ("paper.pdf", "template.pptx", "existing_deck.pptx"):
        p = os.path.join(assets, fn)
        if os.path.exists(p):
            shutil.copy2(p, os.path.join(ain, fn))
    acase_obj = {
        "case_id": "ci-v6-adapt",
        "title": "CI existing deck validation",
        "paper": os.path.join(ain, "paper.pdf"),
        "template": os.path.join(ain, "template.pptx"),
        "figures_dir": ain,
        "existing_deck": os.path.join(ain, "existing_deck.pptx"),
        "slide_count": 3,
        "audience": "组会",
        "duration_min": 8,
        "output_contract": {"report_url": None, "slide_count": 3},
    }
    acase = os.path.join(ain, "case.json")
    save(acase, acase_obj)
    asteps = {}
    asteps["01"] = run_step(os.path.join(scripts, "01_env_probe.py"), [awork], root, env, 180)
    asteps["02"] = run_step(os.path.join(scripts, "02_pdf_inventory.py"),
                            [acase_obj["paper"], awork], root, env, 300)
    asteps["03"] = run_step(os.path.join(scripts, "03_template_inspect.py"),
                            [acase_obj["template"], awork], root, env, 180)
    asteps["04b"] = run_step(os.path.join(scripts, "04b_deck_adapt.py"),
                             [acase_obj["existing_deck"], awork], root, env, 180)
    aspec = os.path.join(awork, "deck_spec.json")
    askel = load(aspec, {}) or {}
    aslides = askel.get("slides") or []
    unfilled_code = None
    filled_ok = False
    if len(aslides) >= 3:
        unfilled_code = run_step(os.path.join(scripts, "spec_preflight.py"),
                                 [acase, aspec, "--workdir", awork], root, env, 180)["code"]
        aslides[0]["title_src"] = "p.1 Title"
        aslides[0]["note"] = "开场：沿用旧 deck 标题页并保留原有副标题。"
        aslides[1]["title_src"] = "p.4 §4.1 Table 2"
        aslides[1]["note"] = "主要结果：F1 为 92.7，相较基线 89.5 提升 3.2。"
        for b in aslides[1].get("bullets", []):
            b["src"] = "p.4 §4.1 Table 2"
        aslides[2]["title_src"] = "p.4 §4.2 Fig. 2"
        aslides[2]["note"] = "消融结果：移除 G 后 F1 降至 90.2，移除 F 后降至 88.4。"
        fig = aslides[2].get("figure")
        if isinstance(fig, dict):
            fig.update({"ref": "Fig. 2", "caption": "Fig. 2. Ablation bars A/B/C.",
                        "src": "p.4 Fig. 2"})
        askel["meta"]["slide_count_target"] = 3
        save(aspec, askel)
        afill = run_step(os.path.join(scripts, "spec_preflight.py"),
                         [acase, aspec, "--workdir", awork], root, env, 180)
        asteps["preflight"] = afill
        filled_ok = afill["code"] == 0
    if filled_ok:
        asteps["09"] = run_step(os.path.join(scripts, "09_finalize.py"),
                                [acase, aspec, acase_obj["template"], aout, awork], root, env, 600)
    ares = load(os.path.join(aout, "result.json"), {}) or {}
    amr = ares.get("main_result") or {}
    report["cases"]["adapt"] = {
        "steps": asteps,
        "unfilled_preflight_code": unfilled_code,
        "result": {"status": ares.get("status"), "slides": ares.get("slide_count"),
                   "adapted": amr.get("adapted"), "lint_failed": amr.get("lint_failed"),
                   "violations": amr.get("render_violations"), "evidence": amr.get("evidence_issues"),
                   "uncertainty": ares.get("uncertainty")},
        "ok": bool(
            unfilled_code == 1 and filled_ok
            and asteps.get("09", {}).get("code") == 0
            and ares.get("status") == "success" and ares.get("slide_count") == 3
            and amr.get("adapted") is True and amr.get("adapt_map")
            and amr.get("lint_failed") == [] and amr.get("render_violations") == 0
            and amr.get("evidence_issues") == 0
            and os.path.exists(os.path.join(aout, "adapt_map.json"))
            and os.path.exists(os.path.join(aout, "deck_spec.adapted.json"))
        ),
    }

    report["all_ok"] = bool(report["cases"]["normal"]["ok"] and report["cases"]["adapt"]["ok"])
    save(args.out, report)
    print("V6_CLEANROOM_%s %s" % ("OK" if report["all_ok"] else "FAIL",
                                  os.path.abspath(args.out)))
    print(json.dumps({k: {kk: vv for kk, vv in v.items() if kk != "steps"}
                      for k, v in report["cases"].items()}, ensure_ascii=False, indent=2))
    if not args.workdir:
        shutil.rmtree(root, ignore_errors=True)
    return 0 if report["all_ok"] else 1


if __name__ == "__main__":
    sys.exit(main())
