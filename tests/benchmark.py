# -*- coding: utf-8 -*-
"""Local synthetic benchmark: B0 naive baseline vs current Skill (NOT official).

Same 7-page synthetic spec, same template, same local PowerPoint COM renderer,
same 05 parser and 07 lint. B0 uses plain python-pptx (default 4:3 template,
fixed 28/16pt, stretched images, no footer/notes/inheritance). The Skill
condition runs 08_repair_loop.py (04+05 bounded loop) + 07 lint.

Requires Windows + PowerPoint (COM) because the local render hook uses COM;
on other systems set RENDER_HOOK to any command rendering <pptx> <outdir>.
No LLM calls are made; only script wall time is measured.
"""
import json
import os
import shutil
import subprocess
import sys
import time

TESTS = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(TESTS)
S = os.path.join(ROOT, "scripts")
ASSETS = os.path.join(TESTS, "assets")
BENCH = os.path.join(TESTS, "_bench")
HOOK = "python " + os.path.join(TESTS, "hook_render_pdf.py")
HOOK_PY = os.path.join(TESTS, "hook_render_pdf.py")
PY = sys.executable
TPL = os.path.join(ASSETS, "template.pptx")
FIG1 = os.path.join(ASSETS, "fig1.png")
FIG2 = os.path.join(ASSETS, "fig2.png")
FIG_WIDE = os.path.join(ASSETS, "fig_wide.png")


def run(script_or_path, args, workdir, hook=False, timeout=900):
    env = os.environ.copy()
    env["WORK_DIR"] = workdir
    if hook:
        env["RENDER_HOOK"] = os.environ.get("RENDER_HOOK", HOOK)
    else:
        env.pop("RENDER_HOOK", None)
    cmd = [PY, script_or_path] + args
    t0 = time.time()
    p = subprocess.run(cmd, capture_output=True, env=env, timeout=timeout)
    out = (p.stdout or b"") + (p.stderr or b"")
    return p.returncode, round(time.time() - t0, 2), out


def load(path, default=None):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default


def com_render(pptx, outdir):
    os.makedirs(outdir, exist_ok=True)
    t0 = time.time()
    p = subprocess.run([PY, HOOK_PY, pptx, outdir], capture_output=True, timeout=600)
    return round(time.time() - t0, 2), p.returncode


def make_spec():
    return {
        "meta": {"author": "benchmark", "date": "2026-12"},
        "slides": [
            {"id": 1, "role": "title", "title": "版式约束验证", "subtitle": "本地合成案例 · 非官方结果",
             "note": "开场"},
            {"id": 2, "role": "agenda", "title": "汇报提纲", "title_src": "p.1",
             "bullets": [{"text": "背景与问题", "level": 0, "src": "p.1"},
                         {"text": "方法与结果", "level": 0, "src": "p.2"},
                         {"text": "消融与限制", "level": 0, "src": "p.3"}],
             "note": "提纲"},
            {"id": 3, "role": "content",
             "title": "面向长标题版式约束的自动排版验证：当标题超过版心宽度时字号阶梯缩字与两行换行判定是否按规则生效并保留可解释记录",
             "title_src": "p.1",
             "bullets": [{"text": "长标题应自动缩字而不越界", "level": 0, "src": "p.1"},
                         {"text": "决策记录在 build_log.title_fit", "level": 0, "src": "p.1"}],
             "note": "长标题"},
            {"id": 4, "role": "two_col", "title": "宽图封面适配", "title_src": "p.1",
             "bullets": [{"text": "图按容器裁切，不拉伸", "level": 0, "src": "p.1"},
                         {"text": "crop 值写入 build_log", "level": 0, "src": "p.2"}],
             "figure": {"file": FIG_WIDE, "ref": "Fig. 1", "caption": "Fig. 1 宽图示例",
                        "src": "p.1 Fig. 1", "fit": "cover", "side": "right"},
             "note": "cover 裁切"},
            {"id": 5, "role": "figure", "title": "四图网格", "title_src": "p.2", "bullets": [],
             "figures": [
                 {"file": FIG1, "ref": "Fig. 1", "caption": "Fig. 1", "src": "p.1", "fit": "contain", "side": "full"},
                 {"file": FIG2, "ref": "Fig. 2", "caption": "Fig. 2", "src": "p.2", "fit": "contain", "side": "full"},
                 {"file": FIG_WIDE, "ref": "Fig. 3", "caption": "Fig. 3", "src": "p.2", "fit": "cover", "side": "full"},
                 {"file": FIG2, "ref": "Fig. 4", "caption": "Fig. 4", "src": "p.2", "fit": "contain", "side": "full"}],
             "note": "网格"},
            {"id": 6, "role": "content", "title": "超长要点自动拆页", "title_src": "p.2",
             "bullets": [{"text": ("这是一条用于触发文本框溢出实测的长要点文本，包含研究背景与实验描述，用于验证修复循环是否按规则拆页。" * 10) + x,
                          "level": 0, "src": "p.2"} for x in ("一", "二", "三")],
             "note": "拆页"},
            {"id": 7, "role": "closing", "title": "谢谢", "subtitle": "欢迎提问", "note": "结束"},
        ],
    }


def build_b0(spec, out_pptx):
    from pptx import Presentation
    from pptx.util import Inches, Pt

    prs = Presentation()  # default 4:3 template, no adaptation
    blank = prs.slide_layouts[6]
    for s in spec["slides"]:
        sl = prs.slides.add_slide(blank)
        tb = sl.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(8.5), Inches(1.2))
        tb.name = "Title"
        tf = tb.text_frame
        tf.text = s.get("title", "")
        tf.paragraphs[0].runs[0].font.size = Pt(28)
        bullets = s.get("bullets") or []
        if bullets:
            bb = sl.shapes.add_textbox(Inches(0.5), Inches(1.6), Inches(8.5), Inches(5.0))
            bb.name = "Body"
            tf2 = bb.text_frame
            tf2.word_wrap = True
            for i, b in enumerate(bullets):
                p = tf2.paragraphs[0] if i == 0 else tf2.add_paragraph()
                p.text = "\u2022 " + b.get("text", "")
                for r in p.runs:
                    r.font.size = Pt(16)
        figs = list(s.get("figures") or [])
        if s.get("figure"):
            figs.append(s["figure"])
        if figs and figs[0].get("file") and os.path.exists(figs[0]["file"]):
            sl.shapes.add_picture(figs[0]["file"], Inches(2.5), Inches(2.0), Inches(5.0), Inches(3.5))
    prs.save(out_pptx)


def summarize(outdir, workdir):
    r = load(os.path.join(outdir, "render_report.json"), {}) or {}
    c = load(os.path.join(workdir, "consistency_report.json"), {}) or {}
    b = load(os.path.join(workdir, "build_log.json"), {}) or {}
    rl = load(os.path.join(workdir, "repair_log.json"), {}) or {}
    figs = [f for s in (b.get("slides") or []) for f in (s.get("figures") or [])]
    covs = [p.get("token_coverage") for p in (r.get("per_page") or []) if p.get("token_coverage") is not None]
    checks = {x.get("id"): x.get("passed") for x in (c.get("checks") or [])}
    return {
        "slides": r.get("page_count_pptx"),
        "inheritance": b.get("inheritance"),
        "figures_placed": len(figs),
        "cover_crops": sum(1 for f in figs if (f.get("placed") or {}).get("fit") == "cover"
                           and sum(((f.get("placed") or {}).get("crop") or {}).values()) > 0.05),
        "picture_aspect_passed": checks.get("picture_aspect"),
        "contrast_passed": checks.get("contrast"),
        "lint_passed": (c.get("summary") or {}).get("passed"),
        "lint_total": (c.get("summary") or {}).get("total"),
        "min_token_coverage": round(min(covs), 3) if covs else None,
        "render_violations": len(r.get("violations") or []),
        "title_overflow_slides": len([s for s in (b.get("slides") or [])
                                      if (s.get("title_fit") or {}).get("rule") == "R-TITLE-OVERFLOW"]),
        "overflow_slides": len([s for s in (b.get("slides") or []) if (s.get("fit") or {}).get("overflow")]),
        "repair_status": rl.get("status"),
        "repair_rounds": len(rl.get("rounds") or []),
    }


def main():
    if not os.path.exists(TPL):
        p = subprocess.run([PY, os.path.join(TESTS, "make_test_assets.py")], capture_output=True, text=True)
        if p.returncode != 0:
            print("asset generation failed:", (p.stderr or "")[-400:])
            sys.exit(2)
    os.makedirs(BENCH, exist_ok=True)
    spec = make_spec()
    spec_path = os.path.join(BENCH, "deck_spec.json")
    with open(spec_path, "w", encoding="utf-8") as f:
        json.dump(spec, f, ensure_ascii=False, indent=2)
    # probes for both conditions
    probes = os.path.join(BENCH, "probes")
    os.makedirs(probes, exist_ok=True)
    run(os.path.join(S, "01_env_probe.py"), [probes], probes)
    run(os.path.join(S, "03_template_inspect.py"), [TPL, probes], probes)
    timing = {}

    # ---- B0 naive --------------------------------------------------------
    d0 = os.path.join(BENCH, "B0")
    w0 = os.path.join(d0, "work")
    os.makedirs(w0, exist_ok=True)
    shutil.copyfile(os.path.join(probes, "template_report.json"), os.path.join(w0, "template_report.json"))
    shutil.copyfile(os.path.join(probes, "env_report.json"), os.path.join(w0, "env_report.json"))
    t0 = time.time()
    build_b0(spec, os.path.join(d0, "deck.pptx"))
    t_b0 = round(time.time() - t0, 2)
    t_ren, _rc = com_render(os.path.join(d0, "deck.pptx"), d0)
    run(os.path.join(S, "05_render_check.py"),
        [os.path.join(d0, "deck.pptx"), d0, "--workdir", w0, "--pdf", os.path.join(d0, "deck.pdf")], w0, hook=False)
    run(os.path.join(S, "07_consistency_lint.py"), [os.path.join(d0, "deck.pptx"), w0], w0)
    timing["B0"] = {"build_s": t_b0, "render_s": t_ren}

    # ---- Skill (current v3) ---------------------------------------------
    d2 = os.path.join(BENCH, "Skill")
    w2 = os.path.join(d2, "work")
    os.makedirs(w2, exist_ok=True)
    shutil.copyfile(os.path.join(probes, "template_report.json"), os.path.join(w2, "template_report.json"))
    shutil.copyfile(os.path.join(probes, "env_report.json"), os.path.join(w2, "env_report.json"))
    c2, t2, out2 = run(os.path.join(S, "08_repair_loop.py"),
                       [spec_path, TPL, os.path.join(d2, "deck.pptx"), w2,
                        "--outdir", d2, "--max-rounds", "2"], w2, hook=True)
    run(os.path.join(S, "07_consistency_lint.py"), [os.path.join(d2, "deck.pptx"), w2], w2)
    timing["Skill"] = {"pipeline_s": t2, "code": c2}

    summary = {"note": "local synthetic benchmark, not official; LLM requests not measured",
               "B0_naive": summarize(d0, w0), "Skill": summarize(d2, w2), "timing": timing}
    out_path = os.path.join(BENCH, "bench_summary.json")
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(summary, f, ensure_ascii=False, indent=2)
    print("BENCH_OK", out_path)
    print(json.dumps({"B0_naive": summary["B0_naive"], "Skill": summary["Skill"],
                      "timing": timing}, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
