#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Portable platform-layout preflight for academic-deck-builder.

Runs the Skill as an installed package against a platform-like directory layout:

  <root>/skills/weekly-skill/   (copied Skill text files, no tests/git/pycache)
  <root>/input/case.json, paper.pdf, template.pptx, figures
  <root>/work/                  (mainline.json, deck_spec.json, intermediate reports)
  <root>/output/                (deck.pptx, deck.pdf, result.json, ...)

It runs 01 -> 02 -> 03 -> 09_finalize with the real soffice renderer when one is
available, checks the result contract and artifacts, and can optionally exercise
the no-renderer and FORCE_PPTX_MIN fallbacks. No network or platform submission.

Usage:
  python tests/platform_preflight.py --skill . --assets tests/assets \
      --fixtures tests/fixtures --out preflight_report.json --check-fallbacks
"""
import argparse
import json
import os
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile

SKIP_DIRS = {".git", "tests", "__pycache__", "_bench", "_out", "_work",
             "work", "output", ".pytest_cache", "preflight_run"}
BINARY_EXTS = {".pyc", ".pyo", ".png", ".jpg", ".jpeg", ".gif", ".pdf", ".pptx",
               ".zip", ".exe", ".dll", ".so", ".bin"}


def _load(path, default=None):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default


def _save(path, obj):
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)


def copy_skill(skill_root, dst):
    files = []
    total = 0
    binaries = []
    for dp, dns, fns in os.walk(skill_root):
        dns[:] = [d for d in dns if d not in SKIP_DIRS and not d.startswith(".")]
        for fn in fns:
            src = os.path.join(dp, fn)
            rel = os.path.relpath(src, skill_root)
            if rel.split(os.sep)[0] in SKIP_DIRS:
                continue
            ext = os.path.splitext(fn)[1].lower()
            if ext in BINARY_EXTS:
                binaries.append(rel)
                continue
            out = os.path.join(dst, rel)
            os.makedirs(os.path.dirname(out), exist_ok=True)
            shutil.copy2(src, out)
            files.append(rel)
            total += os.path.getsize(src)
    return {"files": len(files), "bytes": total, "binaries": binaries,
            "has_skill": os.path.exists(os.path.join(dst, "SKILL.md")),
            "has_scripts": os.path.isdir(os.path.join(dst, "scripts"))}


def _replace_figs(obj, fig_map):
    """Recursively rewrite figure file references to temp input copies."""
    if isinstance(obj, dict):
        for k, v in list(obj.items()):
            if k in ("file", "path") and isinstance(v, str):
                base = os.path.basename(v.replace("\\", "/"))
                if base in fig_map:
                    obj[k] = fig_map[base]
            else:
                _replace_figs(v, fig_map)
    elif isinstance(obj, list):
        for v in obj:
            _replace_figs(v, fig_map)


def find_soffice():
    s = shutil.which("soffice") or shutil.which("libreoffice")
    if s:
        return s
    if os.name == "nt":
        pf = os.environ.get("ProgramFiles", r"C:\Program Files")
        for rel in ("LibreOffice/program/soffice.com", "LibreOffice/program/soffice.exe"):
            p = os.path.join(pf, *rel.split("/"))
            if os.path.exists(p):
                return p
    return None


def run_step(script, args, cwd, env, timeout=600):
    t0 = time.time()
    p = subprocess.run([sys.executable, script] + args, cwd=cwd, env=env,
                       capture_output=True, timeout=timeout)
    out = (p.stdout or b"").decode("utf-8", "replace")
    err = (p.stderr or b"").decode("utf-8", "replace")
    return {"code": p.returncode, "elapsed_s": round(time.time() - t0, 2),
            "stdout_tail": out[-400:], "stderr_tail": err[-400:]}


def deck_slide_count(path):
    try:
        with zipfile.ZipFile(path) as z:
            return len([n for n in z.namelist()
                        if n.startswith("ppt/slides/slide") and n.endswith(".xml")])
    except Exception:
        return None


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("--skill", required=True)
    ap.add_argument("--assets", required=True)
    ap.add_argument("--fixtures", required=True)
    ap.add_argument("--out", default="preflight_report.json")
    ap.add_argument("--workdir", default="", help="keep run dir here (default temp)")
    ap.add_argument("--renderer", choices=["auto", "soffice", "hook"], default="auto")
    ap.add_argument("--check-fallbacks", action="store_true")
    args = ap.parse_args(argv)

    skill_src = os.path.abspath(args.skill)
    assets = os.path.abspath(args.assets)
    fixtures = os.path.abspath(args.fixtures)
    root = os.path.abspath(args.workdir) if args.workdir else tempfile.mkdtemp(prefix="deck_preflight_")
    if os.path.isdir(root) and args.workdir:
        shutil.rmtree(root)
    os.makedirs(root, exist_ok=True)
    input_dir = os.path.join(root, "input")
    work_dir = os.path.join(root, "work")
    out_dir = os.path.join(root, "output")
    skill_dir = os.path.join(root, "skills", "weekly-skill")
    for d in (input_dir, work_dir, out_dir, skill_dir):
        os.makedirs(d, exist_ok=True)

    report = {"kind": "platform-layout-preflight", "root": root,
              "skill_source": skill_src, "checks": {}}
    pkg = copy_skill(skill_src, skill_dir)
    report["package"] = pkg

    # input layout
    for fn in ("paper.pdf", "template.pptx", "fig1.png", "fig2.png"):
        p = os.path.join(assets, fn)
        if os.path.exists(p):
            shutil.copy2(p, os.path.join(input_dir, fn))
    fig_map = {fn: os.path.join(input_dir, fn) for fn in ("fig1.png", "fig2.png")
               if os.path.exists(os.path.join(input_dir, fn))}
    case_src = _load(os.path.join(assets, "case.json"), {}) or {}
    case = dict(case_src)
    case["paper"] = os.path.join(input_dir, "paper.pdf")
    case["template"] = os.path.join(input_dir, "template.pptx")
    case["figures_dir"] = input_dir
    case.setdefault("slide_count", 8)
    case.setdefault("output_contract", {"report_url": None, "slide_count": case["slide_count"]})
    if isinstance(case.get("output_contract"), dict):
        case["output_contract"].setdefault("report_url", None)
        case["output_contract"].setdefault("slide_count", case["slide_count"])
    _save(os.path.join(input_dir, "case.json"), case)
    for fn in ("mainline.json", "deck_spec.json"):
        obj = _load(os.path.join(fixtures, fn), {}) or {}
        _replace_figs(obj, fig_map)
        _save(os.path.join(work_dir, fn), obj)
    spec_path = os.path.join(work_dir, "deck_spec.json")
    template_path = case["template"]
    case_path = os.path.join(input_dir, "case.json")

    # environment: platform-like, no RENDER_HOOK unless explicitly chosen
    env = dict(os.environ)
    env.pop("RENDER_HOOK", None)
    env.pop("SOFFICE_BIN", None)
    env.pop("WORK_DIR", None)
    env.pop("PYTHONPATH", None)
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONDONTWRITEBYTECODE"] = "1"
    env["PPTX_NO_PIP"] = "1"
    soffice = None
    if args.renderer in ("auto", "soffice"):
        soffice = find_soffice()
        if soffice:
            env["PATH"] = os.path.dirname(soffice) + os.pathsep + env.get("PATH", "")
    if not soffice and args.renderer == "auto" and env.get("RENDER_HOOK"):
        pass
    elif args.renderer == "hook" and env.get("RENDER_HOOK"):
        soffice = None

    s = os.path.join(skill_dir, "scripts")
    t0 = time.time()
    steps = {}
    steps["01"] = run_step(os.path.join(s, "01_env_probe.py"), [work_dir], root, env, 180)
    steps["02"] = run_step(os.path.join(s, "02_pdf_inventory.py"),
                           [case["paper"], work_dir, "--no-previews"], root, env, 300)
    steps["03"] = run_step(os.path.join(s, "03_template_inspect.py"),
                           [template_path, work_dir], root, env, 180)
    preflight_path = os.path.join(s, "spec_preflight.py")
    has_spec_preflight = os.path.exists(preflight_path)
    if has_spec_preflight and all(steps[k]["code"] == 0 for k in ("01", "02", "03")):
        steps["preflight"] = run_step(preflight_path,
                                      [case_path, spec_path, "--workdir", work_dir],
                                      root, env, 180)
    if all(steps[k]["code"] == 0 for k in steps):
        steps["09"] = run_step(os.path.join(s, "09_finalize.py"),
                               [case_path, spec_path, template_path, out_dir, work_dir],
                               root, env, 600)
    report["steps"] = steps
    report["elapsed_s"] = round(time.time() - t0, 2)
    report["renderer_used"] = "soffice" if soffice else ("hook" if env.get("RENDER_HOOK") else "none")

    res = _load(os.path.join(out_dir, "result.json"), {}) or {}
    rend = _load(os.path.join(out_dir, "render_report.json"), {}) or {}
    build = _load(os.path.join(out_dir, "build_log.json"), {}) or {}
    fin = _load(os.path.join(out_dir, "finalize_stages.json"), {}) or {}
    n_slides = deck_slide_count(os.path.join(out_dir, "deck.pptx"))
    pages_dir = os.path.join(out_dir, "pages")
    n_pages = len([f for f in os.listdir(pages_dir) if f.endswith(".png")]) if os.path.isdir(pages_dir) else 0
    contract_keys = list((case.get("output_contract") or {}).keys())
    missing_contract = [k for k in contract_keys if k not in res]
    artifacts = {fn: os.path.exists(os.path.join(out_dir, fn)) for fn in
                 ("result.json", "deck.pptx", "deck.pdf", "build_log.json",
                  "render_report.json", "consistency_report.json", "evidence_map.json",
                  "finalize_stages.json")}
    pycache = []
    for dp, dns, _fn in os.walk(skill_dir):
        if "__pycache__" in dns:
            pycache.append(os.path.relpath(os.path.join(dp, "__pycache__"), skill_dir))
    checks = {
        "package_text_only": len(pkg["binaries"]) == 0 and pkg["has_skill"] and pkg["has_scripts"],
        "steps_all_zero": all(v["code"] == 0 for v in steps.values()) and "09" in steps,
        "result_success": res.get("status") == "success",
        "contract_keys_present": not missing_contract,
        "case_id_match": res.get("case_id") == case.get("case_id"),
        "slide_count_match": bool(n_slides) and res.get("slide_count") == n_slides
                             and n_slides <= int(case.get("slide_count") or n_slides),
        "artifacts_present": all(artifacts.values()),
        "previews_present": n_pages >= (n_slides or 0),
        "template_inheritance": build.get("inheritance") is True and build.get("backend") == "python-pptx",
        "render_clean": rend.get("status") == "rendered" and rend.get("page_count_match") is True
                        and not (rend.get("violations") or []),
        "no_pycache_in_skill": len(pycache) == 0,
    }
    if soffice:
        checks["real_soffice_used"] = rend.get("render_engine") == "soffice"
    if has_spec_preflight:
        pre_rep = _load(os.path.join(work_dir, "spec_preflight_report.json"), {}) or {}
        checks["spec_preflight_passed"] = (
            steps.get("preflight", {}).get("code") == 0
            and pre_rep.get("status") in ("pass", "warn")
            and (pre_rep.get("counts") or {}).get("errors") == 0
            and os.path.exists(os.path.join(out_dir, "spec_preflight_report.json"))
        )
        report["preflight_report"] = {
            "status": pre_rep.get("status"), "counts": pre_rep.get("counts"),
            "output_copied": os.path.exists(os.path.join(out_dir, "spec_preflight_report.json")),
        }
    report["result_summary"] = {
        "status": res.get("status"), "case_id": res.get("case_id"),
        "slide_count": res.get("slide_count"), "deck_slides": n_slides, "pages": n_pages,
        "uncertainty": res.get("uncertainty"), "render_engine": rend.get("render_engine"),
        "violations": len(rend.get("violations") or []),
        "inheritance": build.get("inheritance"), "backend": build.get("backend"),
        "missing_contract": missing_contract, "artifacts": artifacts, "pycache": pycache,
        "finalize_stages": [(x.get("stage"), x.get("code"), x.get("ok"))
                            for x in fin.get("stages", [])],
    }

    # optional fallbacks: no renderer -> honest exit 2; FORCE_PPTX_MIN -> exit 0
    if args.check_fallbacks:
        no_dir = os.path.join(root, "fallback", "no_renderer")
        os.makedirs(no_dir, exist_ok=True)
        env_no = dict(env)
        env_no.pop("RENDER_HOOK", None)
        env_no.pop("SOFFICE_BIN", None)
        env_no["PATH"] = os.path.dirname(sys.executable)
        r_no = run_step(os.path.join(s, "05_render_check.py"),
                        [os.path.join(out_dir, "deck.pptx"), no_dir, "--workdir", work_dir],
                        root, env_no, 180)
        rep_no = _load(os.path.join(no_dir, "render_report.json"), {}) or {}
        checks["fallback_no_renderer_honest"] = (r_no["code"] == 2 and
                                                 rep_no.get("status") == "render_unavailable" and
                                                 not os.path.isdir(os.path.join(no_dir, "pages")))
        report["fallback_no_renderer"] = {"step": r_no, "status": rep_no.get("status")}

        min_dir = os.path.join(root, "fallback", "pptx_min")
        os.makedirs(min_dir, exist_ok=True)
        env_min = dict(env)
        env_min["FORCE_PPTX_MIN"] = "1"
        mm = os.path.join(min_dir, "work")
        os.makedirs(mm, exist_ok=True)
        r_min = run_step(os.path.join(s, "04_deck_build.py"),
                         [spec_path, template_path, os.path.join(min_dir, "deck.pptx"), mm],
                         root, env_min, 300)
        bl_min = _load(os.path.join(mm, "build_log.json"), {}) or {}
        checks["fallback_pptx_min_builds"] = (r_min["code"] == 0 and
                                              os.path.exists(os.path.join(min_dir, "deck.pptx")) and
                                              bl_min.get("backend") == "pptx_min")
        report["fallback_pptx_min"] = {"step": r_min, "backend": bl_min.get("backend"),
                                       "deviations": bl_min.get("deviations")}

    # v6-only full clean-room (normal + existing deck) if the test is present
    cleanroom_script = os.path.join(skill_src, "tests", "linux_v6_cleanroom.py")
    if has_spec_preflight and os.path.exists(cleanroom_script):
        clean_out = os.path.join(root, "linux_v6_cleanroom.json")
        r_clean = run_step(cleanroom_script,
                           ["--skill", skill_src, "--assets", assets,
                            "--fixtures", fixtures, "--out", clean_out],
                           root, env, 900)
        clean_rep = _load(clean_out, {}) or {}
        checks["v6_cleanroom_ok"] = (r_clean["code"] == 0 and clean_rep.get("all_ok") is True)
        report["v6_cleanroom"] = {
            "step": r_clean,
            "all_ok": clean_rep.get("all_ok"),
            "package": clean_rep.get("package"),
            "cases": {k: {"ok": v.get("ok"), "result": v.get("result"),
                          "preflight": v.get("preflight"),
                          "unfilled_preflight_code": v.get("unfilled_preflight_code")}
                      for k, v in (clean_rep.get("cases") or {}).items()},
        }

    report["checks"] = checks
    report["ok"] = all(bool(v) for v in checks.values())
    report["verdict"] = "PREFLIGHT_OK" if report["ok"] else "PREFLIGHT_FAILED"
    _save(args.out, report)
    print("%s %s checks=%d/%d status=%s renderer=%s slides=%s elapsed=%.1fs" % (
        report["verdict"], os.path.abspath(args.out),
        sum(1 for v in checks.values() if v), len(checks),
        res.get("status"), rend.get("render_engine"), n_slides, report["elapsed_s"]))
    if not args.workdir:
        shutil.rmtree(root, ignore_errors=True)
    return 0 if report["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())
