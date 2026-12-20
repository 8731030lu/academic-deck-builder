# -*- coding: utf-8 -*-
"""v3 test suite: A7-A26 regression + adversarial checks (NOT official scoring).

Runs against ../scripts with the local PowerPoint COM RENDER_HOOK (Windows).
Self-bootstraps: generates tests/assets via make_test_assets.py, runs 01/02/03
into tests/_work/main, copies fixtures (mainline/deck_spec), runs 09_finalize
once to create the main deck, then runs A7-A26. Writes test_report_v3.json.
A check that needs a real renderer is skipped/failed honestly when COM or
PowerPoint is unavailable (run on Windows for the full 19/19 suite).
"""
import json
import os
import shutil
import subprocess
import sys

TESTS = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(TESTS)
LT = os.path.join(TESTS, "assets")
V3S = os.path.join(ROOT, "scripts")
OUT = os.path.join(TESTS, "_out", "tests")
MAIN_OUT = os.path.dirname(OUT)
WORK = os.path.join(TESTS, "_work", "tests")
SRC_WORK = os.path.join(TESTS, "_work", "main")
HOOK = "python " + os.path.join(TESTS, "hook_render_pdf.py")
PY = sys.executable

os.makedirs(OUT, exist_ok=True)
os.makedirs(WORK, exist_ok=True)


def run(script, args, workdir, hook=True, env_extra=None):
    env = os.environ.copy()
    env["WORK_DIR"] = workdir
    if hook:
        env["RENDER_HOOK"] = HOOK
    else:
        env.pop("RENDER_HOOK", None)
    if env_extra:
        env.update(env_extra)
    p = subprocess.run([PY, os.path.join(V3S, script)] + args,
                       capture_output=True, env=env, timeout=600)
    out = (p.stdout or b"").decode("utf-8", "replace") + (p.stderr or b"").decode("utf-8", "replace")
    return p.returncode, out


def prep_work(name):
    w = os.path.join(WORK, name)
    os.makedirs(w, exist_ok=True)
    for fn in ["template_report.json", "env_report.json", "mainline.json", "pdf_report.json"]:
        src = os.path.join(SRC_WORK, fn)
        if os.path.exists(src):
            shutil.copyfile(src, os.path.join(w, fn))
    return w


def load(path, default=None):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default


def save(path, obj):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)


# ---- bootstrap assets + main-work probes + main deck ----------------------
def _fix_paths(obj):
    if isinstance(obj, dict):
        return {k: _fix_paths(v) for k, v in obj.items()}
    if isinstance(obj, list):
        return [_fix_paths(v) for v in obj]
    if isinstance(obj, str) and obj.startswith("bohrium/local-test/"):
        return os.path.join(LT, obj.split("bohrium/local-test/", 1)[1].replace("/", os.sep))
    return obj


def _bootstrap():
    if not os.path.exists(os.path.join(LT, "template.pptx")):
        p = subprocess.run([PY, os.path.join(TESTS, "make_test_assets.py")], capture_output=True, text=True)
        print("BOOTSTRAP assets code", p.returncode, (p.stdout or "")[-200:], (p.stderr or "")[-300:])
    os.makedirs(MAIN_OUT, exist_ok=True)
    os.makedirs(SRC_WORK, exist_ok=True)
    if not os.path.exists(os.path.join(SRC_WORK, "template_report.json")):
        run("01_env_probe.py", [SRC_WORK], SRC_WORK, hook=False)
        run("02_pdf_inventory.py", [os.path.join(LT, "paper.pdf"), SRC_WORK], SRC_WORK, hook=False)
        run("03_template_inspect.py", [os.path.join(LT, "template.pptx"), SRC_WORK], SRC_WORK, hook=False)
    for fn in ("mainline.json", "deck_spec.json"):
        src = os.path.join(TESTS, "fixtures", fn)
        dst = os.path.join(SRC_WORK, fn)
        if not os.path.exists(dst) and os.path.exists(src):
            shutil.copyfile(src, dst)
    sp = os.path.join(SRC_WORK, "deck_spec.json")
    if os.path.exists(sp):
        save(sp, _fix_paths(load(sp, {})))
    if not os.path.exists(os.path.join(MAIN_OUT, "deck.pptx")):
        c, out = run("09_finalize.py", [os.path.join(LT, "case.json"), sp,
                                        os.path.join(LT, "template.pptx"), MAIN_OUT, SRC_WORK],
                     SRC_WORK, hook=True)
        print("BOOTSTRAP finalize code", c, out.strip().splitlines()[-1] if out.strip() else "")


_bootstrap()

# ---- test assets ----------------------------------------------------------
TPL = os.path.join(LT, "template.pptx")
FIG1 = os.path.join(LT, "fig1.png")
FIG2 = os.path.join(LT, "fig2.png")
FIG_WIDE = os.path.join(LT, "fig_wide.png")
if not os.path.exists(FIG_WIDE):
    from PIL import Image, ImageDraw

    im = Image.new("RGB", (800, 450), "white")
    d = ImageDraw.Draw(im)
    for i in range(8):
        d.rectangle([i * 100, 0, i * 100 + 50, 450], fill=(40 + i * 20, 90, 160 - i * 10))
    d.ellipse([250, 120, 550, 330], outline=(200, 30, 30), width=8)
    im.save(FIG_WIDE)

results = []


def record(name, checks):
    passed = all(c["ok"] for c in checks)
    results.append({"name": name, "passed": passed, "checks": checks})
    print(("PASS " if passed else "FAIL ") + name)
    for c in checks:
        if not c["ok"]:
            print("    x %s: %s" % (c["check"], c["detail"]))


def base_spec(slides, meta=None):
    m = {"author": "v3-test", "date": "2026-12"}
    if meta:
        m.update(meta)
    return {"meta": m, "slides": slides}


def build_case(name, spec, lint_work=None):
    w = prep_work(name)
    o = os.path.join(OUT, name)
    os.makedirs(o, exist_ok=True)
    sp = os.path.join(w, "deck_spec.json")
    save(sp, spec)
    c1, out1 = run("04_deck_build.py", [sp, TPL, os.path.join(o, "deck.pptx"), w], w)
    c2, out2 = run("05_render_check.py", [os.path.join(o, "deck.pptx"), o, "--workdir", w], w)
    c3, out3 = run("07_consistency_lint.py", [os.path.join(o, "deck.pptx"), lint_work or w], w)
    return {
        "work": w, "out": o, "spec": sp,
        "build_code": c1, "build_out": out1,
        "render_code": c2, "render_out": out2,
        "lint_code": c3, "lint_out": out3,
        "build_log": load(os.path.join(w, "build_log.json"), {}),
        "render_report": load(os.path.join(o, "render_report.json"), {}),
        "lint": load(os.path.join(lint_work or w, "consistency_report.json"), {}),
    }


# ===========================================================================
# A7 long title -> ladder shrink to 20pt, no overflow
# ===========================================================================
LONG_TITLE = "面向长标题版式约束的自动排版验证：当标题超过版心宽度时字号阶梯缩字与两行换行判定是否按规则生效并保留可解释记录"
b = build_case("A7_long_title", base_spec([
    {"id": 1, "role": "content", "title": LONG_TITLE, "title_src": "p.1",
     "bullets": [{"text": "短要点一", "level": 0, "src": "p.1"},
                 {"text": "短要点二", "level": 0, "src": "p.2"}],
     "note": "长标题测试"},
]))
tf = (b["build_log"].get("slides") or [{}])[0].get("title_fit", {})
record("A7_long_title", [
    {"check": "build_ok", "ok": b["build_code"] == 0, "detail": str(b["build_code"])},
    {"check": "title_shrunk_ladder", "ok": tf.get("size") in (20, 24) and tf.get("fits") is True and tf.get("rule") == "R-TITLE-SHRINK",
     "detail": json.dumps(tf, ensure_ascii=False)[:200]},
    {"check": "no_render_violations", "ok": len(b["render_report"].get("violations", [])) == 0,
     "detail": str(b["render_report"].get("violations"))[:200]},
    {"check": "lint_all_pass", "ok": (b["lint"].get("summary") or {}).get("failed", 1) == 0,
     "detail": str(b["lint"].get("summary"))},
])
a7_title = tf

# ===========================================================================
# A8 cover image -> real crop, aspect error 0, no overflow
# ===========================================================================
b = build_case("A8_cover_crop", base_spec([
    {"id": 1, "role": "two_col", "title": "宽图封面适配", "title_src": "p.1",
     "bullets": [{"text": "要点一：图按容器裁切", "level": 0, "src": "p.1"},
                 {"text": "要点二：不拉伸不变形", "level": 0, "src": "p.2"}],
     "figure": {"file": FIG_WIDE, "ref": "Fig. 1", "caption": "Fig. 1 宽图示例",
                "src": "p.1 Fig. 1", "fit": "cover", "side": "right"},
     "note": "cover 裁切测试"},
]))
fig = ((b["build_log"].get("slides") or [{}])[0].get("figures") or [{}])[0]
pl = fig.get("placed") or {}
crop = pl.get("crop") or {}
lint_checks = {c["id"]: c for c in b["lint"].get("checks", [])}
record("A8_cover_crop", [
    {"check": "build_ok", "ok": b["build_code"] == 0, "detail": str(b["build_code"])},
    {"check": "cover_crop_applied", "ok": pl.get("fit") == "cover" and (crop.get("left", 0) + crop.get("right", 0) + crop.get("top", 0) + crop.get("bottom", 0)) > 0.05,
     "detail": json.dumps(crop)},
    {"check": "aspect_ratio_error_0", "ok": pl.get("aspect_ratio_error") == 0.0, "detail": str(pl.get("aspect_ratio_error"))},
    {"check": "geometry_in_page", "ok": (pl.get("x", 0) >= 0 and pl.get("y", 0) >= 0 and pl.get("x", 0) + pl.get("w", 0) <= 13.334 and pl.get("y", 0) + pl.get("h", 0) <= 7.501),
     "detail": json.dumps({k: pl.get(k) for k in ("x", "y", "w", "h")})},
    {"check": "lint_picture_aspect", "ok": lint_checks.get("picture_aspect", {}).get("passed", False),
     "detail": str(lint_checks.get("picture_aspect", {}).get("failures"))},
    {"check": "no_render_violations", "ok": len(b["render_report"].get("violations", [])) == 0,
     "detail": str(b["render_report"].get("violations"))[:200]},
])

# ===========================================================================
# A9 multi-figure grids: 2 stacked in right column; 4 in 2x2 grid page
# ===========================================================================
b = build_case("A9_multi_figure", base_spec([
    {"id": 1, "role": "content", "title": "两图并排", "title_src": "p.1",
     "bullets": [{"text": "两图同页展示", "level": 0, "src": "p.1"}],
     "figures": [
         {"file": FIG1, "ref": "Fig. 1", "caption": "Fig. 1 训练曲线", "src": "p.1", "fit": "contain", "side": "right"},
         {"file": FIG2, "ref": "Fig. 2", "caption": "Fig. 2 消融实验", "src": "p.2", "fit": "contain", "side": "right"},
     ],
     "note": "两图并排测试"},
    {"id": 2, "role": "figure", "title": "四图网格", "title_src": "p.2",
     "bullets": [],
     "figures": [
         {"file": FIG1, "ref": "Fig. 1", "caption": "Fig. 1", "src": "p.1", "fit": "contain", "side": "full"},
         {"file": FIG2, "ref": "Fig. 2", "caption": "Fig. 2", "src": "p.2", "fit": "contain", "side": "full"},
         {"file": FIG_WIDE, "ref": "Fig. 3", "caption": "Fig. 3", "src": "p.2", "fit": "cover", "side": "full"},
         {"file": FIG2, "ref": "Fig. 4", "caption": "Fig. 4", "src": "p.2", "fit": "contain", "side": "full"},
     ],
     "note": "四图网格测试"},
]))
s0 = (b["build_log"].get("slides") or [{}])[0]
s1 = (b["build_log"].get("slides") or [{}, {}])[1]
f0 = s0.get("figures") or []
f1 = s1.get("figures") or []
record("A9_multi_figure", [
    {"check": "build_ok", "ok": b["build_code"] == 0, "detail": str(b["build_code"])},
    {"check": "two_figures_placed", "ok": len(f0) == 2 and all((x.get("placed") or {}).get("w", 0) > 0 for x in f0),
     "detail": str([(x.get("ref"), (x.get("placed") or {}).get("w")) for x in f0])},
    {"check": "four_figures_placed", "ok": len(f1) == 4 and s1.get("decisions", {}).get("figures") == "R-FIG-GRID",
     "detail": str(len(f1))},
    {"check": "grid_cells_distinct", "ok": len({tuple(round(v, 2) for v in x["cell"]) for x in f1}) == 4,
     "detail": str([x["cell"] for x in f1])},
    {"check": "no_render_violations", "ok": len(b["render_report"].get("violations", [])) == 0,
     "detail": str(b["render_report"].get("violations"))[:200]},
    {"check": "lint_picture_aspect", "ok": {c["id"]: c for c in b["lint"].get("checks", [])}.get("picture_aspect", {}).get("passed", False),
     "detail": ""},
])

# ===========================================================================
# A10 missing fonts -> fallback resolved + recorded, render ok
# ===========================================================================
b = build_case("A10_font_missing", base_spec([
    {"id": 1, "role": "content", "title": "字体缺失回退测试", "title_src": "p.1",
     "bullets": [{"text": "请求了不存在的字体 FontDoesNotExist-XYZ", "level": 0, "src": "p.1"},
                 {"text": "中文回退到已安装的 CJK 字体", "level": 0, "src": "p.2"}],
     "note": "字体回退"},
], meta={"font_latin": "FontDoesNotExist-XYZ", "font_ea": "NoSuchCJK-XYZ",
         "font_title_latin": "FontDoesNotExist-XYZ", "font_title_ea": "NoSuchCJK-XYZ"}))
subs = b["build_log"].get("font_substitutions", [])
fonts = b["build_log"].get("fonts", {})
record("A10_font_missing", [
    {"check": "build_ok", "ok": b["build_code"] == 0, "detail": str(b["build_code"])},
    {"check": "two_substitutions_recorded", "ok": len(subs) >= 2 and all(s.get("requested") in ("FontDoesNotExist-XYZ", "NoSuchCJK-XYZ") for s in subs[:2]),
     "detail": json.dumps(subs, ensure_ascii=False)[:300]},
    {"check": "fallback_fonts_installed", "ok": all(f not in (None, "", "FontDoesNotExist-XYZ", "NoSuchCJK-XYZ") for f in fonts.values()),
     "detail": json.dumps(fonts, ensure_ascii=False)},
    {"check": "no_render_violations", "ok": len(b["render_report"].get("violations", [])) == 0,
     "detail": str(b["render_report"].get("violations"))[:200]},
    {"check": "lint_runs_fonts", "ok": {c["id"]: c for c in b["lint"].get("checks", [])}.get("runs_have_ea_latin", {}).get("passed", False),
     "detail": ""},
])

# ===========================================================================
# A11 low contrast: tamper a run color to #FFF2A8 -> lint must flag contrast
# ===========================================================================
from pptx import Presentation
from pptx.dml.color import RGBColor

w = prep_work("A11_low_contrast")
o = os.path.join(OUT, "A11_low_contrast")
os.makedirs(o, exist_ok=True)
tampered = os.path.join(o, "deck.pptx")
shutil.copyfile(os.path.join(OUT, "..", "deck.pptx"), tampered)
prs = Presentation(tampered)
s3 = list(prs.slides)[2]
done = False
for para in s3.shapes[1].text_frame.paragraphs:
    for r in para.runs:
        r.font.color.rgb = RGBColor(0xFF, 0xF2, 0xA8)
        done = True
        break
    if done:
        break
prs.save(tampered)
c, out3 = run("07_consistency_lint.py", [tampered, w], w)
lint11 = load(os.path.join(w, "consistency_report.json"), {})
cz = {x["id"]: x for x in lint11.get("checks", [])}
record("A11_low_contrast", [
    {"check": "lint_ran", "ok": c == 0, "detail": str(c)},
    {"check": "contrast_flagged", "ok": cz.get("contrast", {}).get("passed") is False and any("FFF2A8" in f for f in cz.get("contrast", {}).get("failures", [])),
     "detail": str(cz.get("contrast", {}).get("failures"))[:200]},
    {"check": "non_contrast_checks_still_pass", "ok": cz.get("inheritance_chain", {}).get("passed", False) and cz.get("picture_aspect", {}).get("passed", False),
     "detail": ""},
])

# ===========================================================================
# A12 no renderer -> honest render_unavailable, exit 2, no fake previews
# ===========================================================================
w = prep_work("A12_no_renderer")
o = os.path.join(OUT, "A12_no_renderer")
if os.path.isdir(o):
    shutil.rmtree(o)
os.makedirs(o, exist_ok=True)
c, out12 = run("05_render_check.py", [os.path.join(OUT, "..", "deck.pptx"), o, "--workdir", w], w, hook=False)
r12 = load(os.path.join(o, "render_report.json"), {})
record("A12_no_renderer", [
    {"check": "exit_2", "ok": c == 2, "detail": str(c)},
    {"check": "status_render_unavailable", "ok": r12.get("status") == "render_unavailable", "detail": str(r12.get("status"))},
    {"check": "no_fabricated_previews", "ok": not r12.get("previews_dir") and not os.path.exists(os.path.join(o, "deck.pdf")),
     "detail": str(r12.get("previews_dir"))},
])

# ===========================================================================
# A13 number mismatch -> 06 flags 99.9 not found in paper text
# ===========================================================================
w = prep_work("A13_number_mismatch")
spec = load(os.path.join(SRC_WORK, "deck_spec.json"), {})
bad = json.loads(json.dumps(spec))
bad["slides"][4]["bullets"][0]["text"] = "F1 = 99.9，较基线 89.5 提升 3.2"
bad_spec = os.path.join(w, "deck_spec_bad.json")
save(bad_spec, bad)
o = os.path.join(OUT, "A13_number_mismatch")
os.makedirs(o, exist_ok=True)
c, out13 = run("06_evidence_map.py", [os.path.join(SRC_WORK, "mainline.json"), bad_spec,
                                       os.path.join(SRC_WORK, "build_log.json"),
                                       os.path.join(OUT, "..", "render_report.json"),
                                       os.path.join(o, "evidence_map.json"),
                                       os.path.join(SRC_WORK, "pdf_report.json")], w)
ev = load(os.path.join(o, "evidence_map.json"), {})
issues = ev.get("checks", {}).get("issues", [])
record("A13_number_mismatch", [
    {"check": "06_ran", "ok": c == 0, "detail": str(c)},
    {"check": "99.9_flagged", "ok": any("99.9" in i and "numbers not found" in i for i in issues),
     "detail": str([i for i in issues if "99.9" in i])[:200]},
])

# ===========================================================================
# A14 repair loop end-to-end: 3 huge bullets -> R3 split twice -> converged
# ===========================================================================
BIG = ("这是一条用于触发文本框溢出实测的长要点文本，包含研究背景与实验描述，用于验证修复循环是否按规则拆页。" * 10)
b14_spec = base_spec([
    {"id": 1, "role": "content", "title": "溢出修复测试", "title_src": "p.1",
     "bullets": [{"text": BIG + "一", "level": 0, "src": "p.1"},
                 {"text": BIG + "二", "level": 0, "src": "p.2"},
                 {"text": BIG + "三", "level": 0, "src": "p.3"}],
     "note": "修复循环测试"},
])
w = prep_work("A14_repair_loop")
o = os.path.join(OUT, "A14_repair_loop")
os.makedirs(o, exist_ok=True)
sp = os.path.join(w, "deck_spec.json")
save(sp, b14_spec)
env = os.environ.copy()
env["WORK_DIR"] = w
env["RENDER_HOOK"] = HOOK
p = subprocess.run([PY, os.path.join(V3S, "08_repair_loop.py"), sp, TPL, os.path.join(o, "deck.pptx"), w,
                    "--outdir", o, "--max-rounds", "2"],
                   capture_output=True, env=env, timeout=600)
out14 = (p.stdout or b"").decode("utf-8", "replace") + (p.stderr or b"").decode("utf-8", "replace")
rl = load(os.path.join(w, "repair_log.json"), {})
rr14 = load(os.path.join(o, "render_report.json"), {})
bl14 = load(os.path.join(w, "build_log.json"), {})
rounds = rl.get("rounds", [])
actions = [a.get("rule") for r in rounds for a in r.get("actions", [])]
record("A14_repair_loop", [
    {"check": "08_ran", "ok": p.returncode == 0, "detail": out14[-200:]},
    {"check": "converged", "ok": rl.get("converged") is True and rl.get("status") == "converged",
     "detail": "status=%s rounds=%d" % (rl.get("status"), len(rounds))},
    {"check": "split_twice", "ok": actions.count("R3-SPLIT") >= 2, "detail": str(actions)},
    {"check": "final_3_slides", "ok": rl.get("final_slide_count") == 3 and len(bl14.get("slides", [])) == 3,
     "detail": "final=%s build=%s" % (rl.get("final_slide_count"), len(bl14.get("slides", [])))},
    {"check": "final_no_violations", "ok": len(rr14.get("violations", [])) == 0,
     "detail": str(rr14.get("violations"))[:200]},
    {"check": "no_overflow_remains", "ok": all(not (s.get("fit") or {}).get("overflow") for s in bl14.get("slides", [])),
     "detail": ""},
])

# ===========================================================================
# A16 metric accuracy: multiline CJK / English / mixed paragraphs
# ===========================================================================
CJK_LONG = ("本研究提出一种两阶段残差门控去噪方法，在公开基准上将 F1 从 89.5 提升至 92.7，"
            "并通过消融实验验证两个模块均具有独立贡献；该方法在低信噪比条件下收益最明显，"
            "但训练成本增加了 18%。" * 2)
ENG_LONG = ("We propose a two-stage residual-gated denoising method that improves F1 from 89.5 to 92.7 "
            "on the public benchmark with 18% extra training cost and consistent gains across seeds; "
            "ablation confirms both modules contribute independently and the gate matters most at low SNR.")
b16 = build_case("A16_metric_accuracy", base_spec([
    {"id": 1, "role": "content", "title": "中文长段换行", "title_src": "p.1",
     "bullets": [{"text": CJK_LONG, "level": 0, "src": "p.1"}], "note": "精度测试"},
    {"id": 2, "role": "content", "title": "英文长段换行", "title_src": "p.2",
     "bullets": [{"text": ENG_LONG, "level": 0, "src": "p.2"}], "note": "精度测试"},
    {"id": 3, "role": "content", "title": "多条短要点", "title_src": "p.1",
     "bullets": [{"text": "第一条要点内容", "level": 0, "src": "p.1"},
                 {"text": "第二条要点内容稍长一些", "level": 0, "src": "p.2"},
                 {"text": "第三条要点用于验证行距预测", "level": 0, "src": "p.3"},
                 {"text": "第四条要点结束", "level": 0, "src": "p.4"}],
     "note": "精度测试"},
]))
errs = []
for p in b16["render_report"].get("per_page", []):
    pred = p.get("predicted_body_span_in")
    meas = p.get("measured_body_line_span_in")
    if pred and meas and pred > 0.05:
        errs.append(abs(pred - meas) / meas)
mean_err = sum(errs) / len(errs) if errs else 1.0
record("A16_metric_accuracy", [
    {"check": "build_render_ok", "ok": b16["render_code"] == 0, "detail": str(b16["render_code"])},
    {"check": "no_render_violations", "ok": len(b16["render_report"].get("violations", [])) == 0,
     "detail": str(b16["render_report"].get("violations"))[:200]},
    {"check": "mean_span_error_le_10pct", "ok": len(errs) >= 2 and mean_err <= 0.10,
     "detail": "mean=%.2f%% per_page=%s" % (100 * mean_err, ["%.2f%%" % (100 * e) for e in errs])},
])

# ===========================================================================
# A17 page-level source check: 92.7 claimed on p.2 -> must be flagged
# ===========================================================================
w = prep_work("A17_src_page_mismatch")
spec = load(os.path.join(SRC_WORK, "deck_spec.json"), {})
bad = json.loads(json.dumps(spec))
bad["slides"][4]["bullets"][0]["src"] = "p.2 §2"
bad_spec = os.path.join(w, "deck_spec_bad_src.json")
save(bad_spec, bad)
o = os.path.join(OUT, "A17_src_page_mismatch")
os.makedirs(o, exist_ok=True)
c, out17 = run("06_evidence_map.py", [os.path.join(SRC_WORK, "mainline.json"), bad_spec,
                                      os.path.join(SRC_WORK, "build_log.json"),
                                      os.path.join(OUT, "..", "render_report.json"),
                                      os.path.join(o, "evidence_map.json"),
                                      os.path.join(SRC_WORK, "pdf_report.json")], w)
ev = load(os.path.join(o, "evidence_map.json"), {})
issues = ev.get("checks", {}).get("issues", [])
page_issue = [i for i in issues if "not found on cited page" in i and "92.7" in i]
record("A17_src_page_mismatch", [
    {"check": "06_ran", "ok": c == 0, "detail": str(c)},
    {"check": "page_mismatch_flagged", "ok": bool(page_issue), "detail": str(page_issue)[:240]},
    {"check": "src_summary_present", "ok": (ev.get("src_checks") or {}).get("page_checked", 0) > 0,
     "detail": json.dumps(ev.get("src_checks"), ensure_ascii=False)},
])

# ===========================================================================
# A18 finalizer: end-to-end result.json, contract keys, status success
# ===========================================================================
w = prep_work("A18_finalize")
spec = load(os.path.join(SRC_WORK, "deck_spec.json"), {})
sp = os.path.join(w, "deck_spec.json")
save(sp, spec)
o = os.path.join(OUT, "A18_finalize")
os.makedirs(o, exist_ok=True)
c, out18 = run("09_finalize.py", [os.path.join(LT, "case.json"), sp, TPL, o, w], w)
res = load(os.path.join(o, "result.json"), {})
stages = load(os.path.join(o, "finalize_stages.json"), {})
record("A18_finalize", [
    {"check": "finalize_ran", "ok": c == 0 and res.get("status") == "success",
     "detail": "code=%s status=%s unc=%s" % (c, res.get("status"), res.get("uncertainty"))},
    {"check": "contract_keys", "ok": "report_url" in res and res.get("slide_count") == 8 and res.get("case_id") == "local-demo-1",
     "detail": "%s %s %s" % (res.get("case_id"), res.get("slide_count"), res.get("report_url"))},
    {"check": "slide_count_ok", "ok": (res.get("main_result") or {}).get("slide_count_ok") is True,
     "detail": str((res.get("main_result") or {}).get("slide_count_ok"))},
    {"check": "evidence_page_checked", "ok": ((res.get("main_result") or {}).get("source_checks") or {}).get("page_checked", 0) > 0,
     "detail": str((res.get("main_result") or {}).get("source_checks"))},
    {"check": "stages_all_ok", "ok": bool(stages.get("stages")) and all(s.get("ok") for s in stages.get("stages", [])),
     "detail": str([(s.get("stage"), s.get("code")) for s in stages.get("stages", [])])},
    {"check": "artifacts_copied", "ok": all(os.path.exists(os.path.join(o, f)) for f in
        ["result.json", "deck.pptx", "deck.pdf", "deck_spec.json", "build_log.json", "render_report.json",
         "consistency_report.json", "evidence_map.json", "repair_log.json"]),
     "detail": ""},
    {"check": "stage_files_present", "ok": all(os.path.exists(os.path.join(w, f)) for f in
        ["metrics_report.json", "layout_plan.json", "build_log.json", "repair_log.json"]),
     "detail": ""},
])

# ===========================================================================
# A19 repair respects hard slide-count ceiling (max-slides 1 -> no split)
# ===========================================================================
w = prep_work("A19_max_slides")
o = os.path.join(OUT, "A19_max_slides")
os.makedirs(o, exist_ok=True)
sp = os.path.join(w, "deck_spec.json")
save(sp, b14_spec)
env = os.environ.copy()
env["WORK_DIR"] = w
env["RENDER_HOOK"] = HOOK
p = subprocess.run([PY, os.path.join(V3S, "08_repair_loop.py"), sp, TPL, os.path.join(o, "deck.pptx"), w,
                    "--outdir", o, "--max-rounds", "3", "--max-slides", "1"],
                   capture_output=True, env=env, timeout=600)
rl = load(os.path.join(w, "repair_log.json"), {})
acts = [(a.get("rule"), a.get("reason", "")) for r in rl.get("rounds", []) for a in r.get("actions", [])]
record("A19_max_slides", [
    {"check": "08_ran", "ok": p.returncode == 0, "detail": str(p.returncode)},
    {"check": "unresolved_honestly", "ok": rl.get("status") == "unresolved" and rl.get("converged") is False,
     "detail": "status=%s" % rl.get("status")},
    {"check": "no_split_beyond_limit", "ok": all(rule != "R3-SPLIT" for rule, _ in acts) and rl.get("final_slide_count") == 1,
     "detail": "final=%s acts=%s" % (rl.get("final_slide_count"), acts)},
    {"check": "max_slides_reason_recorded", "ok": any(rule == "R-UNRESOLVED" and "max_slides_reached" in reason for rule, reason in acts),
     "detail": str(acts)[:240]},
])

# ===========================================================================
# A20 multi-figure evidence: figures[] all mapped + cited
# ===========================================================================
w = prep_work("A20_multi_figure_evidence")
# reuse A9 built deck artifacts
a9_out = os.path.join(OUT, "A9_multi_figure")
a9_work = os.path.join(WORK, "A9_multi_figure")
o = os.path.join(OUT, "A20_multi_figure_evidence")
os.makedirs(o, exist_ok=True)
ml = load(os.path.join(SRC_WORK, "mainline.json"), {})
ml["figures"] = [{"ref": "Fig. 1", "page": 3, "file": "fig1.png"},
                 {"ref": "Fig. 2", "page": 4, "file": "fig2.png"},
                 {"ref": "Fig. 3", "page": 4, "file": "fig_wide.png"},
                 {"ref": "Fig. 4", "page": 4, "file": "fig2.png"}]
ml_path = os.path.join(w, "mainline_a20.json")
save(ml_path, ml)
c, out20 = run("06_evidence_map.py", [ml_path, os.path.join(a9_work, "deck_spec.json"),
                                      os.path.join(a9_work, "build_log.json"),
                                      os.path.join(a9_out, "render_report.json"),
                                      os.path.join(o, "evidence_map.json"),
                                      os.path.join(a9_work, "pdf_report.json")], w)
ev = load(os.path.join(o, "evidence_map.json"), {})
slides_ev = ev.get("slides", [])
n_figs = [len(s.get("figures") or []) for s in slides_ev]
iv = ev.get("checks", {}).get("issues", [])
fig_issues = [i for i in iv if "not cited" in i or "inventory lacks" in i]
record("A20_multi_figure_evidence", [
    {"check": "06_ran", "ok": c == 0, "detail": str(c)[:100]},
    {"check": "figures_arrays_populated", "ok": n_figs[:2] == [2, 4] and all(s.get("figure") for s in slides_ev[:2]),
     "detail": str(n_figs)},
    {"check": "no_figure_citation_issues", "ok": not fig_issues, "detail": str(fig_issues)[:240]},
    {"check": "figure_refs_coverage", "ok": (ev.get("coverage") or {}).get("figure_refs") is True,
     "detail": str((ev.get("coverage") or {}).get("figure_refs"))},
])

# ===========================================================================
# A21 dark template: colors follow background, lint contrast uses background
# ===========================================================================
import zipfile
dark_tpl = os.path.join(LT, "template_dark_test.pptx")
with zipfile.ZipFile(TPL) as zin, zipfile.ZipFile(dark_tpl, "w", zipfile.ZIP_DEFLATED) as zout:
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == "ppt/slideMasters/slideMaster1.xml":
            txt = data.decode("utf-8")
            bg_xml = '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="0B1F3A"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
            if "<p:bg>" in txt:
                import re as _re
                txt = _re.sub(r"<p:bg>.*?</p:bg>", bg_xml, txt, count=1, flags=_re.S)
            else:
                txt = txt.replace("<p:cSld>", "<p:cSld>" + bg_xml, 1)
            data = txt.encode("utf-8")
        zout.writestr(item, data)
w = prep_work("A21_dark_template")
o = os.path.join(OUT, "A21_dark_template")
os.makedirs(o, exist_ok=True)
sp = os.path.join(w, "deck_spec.json")
save(sp, base_spec([
    {"id": 1, "role": "content", "title": "深色模板颜色跟随测试", "title_src": "p.1",
     "bullets": [{"text": "文字颜色应跟随主题 lt1 以保持对比度", "level": 0, "src": "p.1"}],
     "note": "深色模板颜色测试"},
]))
c1, out21a = run("04_deck_build.py", [sp, dark_tpl, os.path.join(o, "deck.pptx"), w], w)
c2, out21b = run("07_consistency_lint.py", [os.path.join(o, "deck.pptx"), w, os.path.join(w, "template_report.json")], w)
bl21 = load(os.path.join(w, "build_log.json"), {})
lint21 = load(os.path.join(w, "consistency_report.json"), {})
cz = {x["id"]: x for x in lint21.get("checks", [])}
cols = bl21.get("colors") or {}
record("A21_dark_template", [
    {"check": "build_ok", "ok": c1 == 0 and c2 == 0, "detail": "%s/%s" % (c1, c2)},
    {"check": "background_detected", "ok": (bl21.get("background") or {}).get("dark_follow_lt1") is True and cols.get("background") == "0B1F3A",
     "detail": json.dumps(bl21.get("background"), ensure_ascii=False)},
    {"check": "text_follows_lt1", "ok": cols.get("title") == "FFFFFF" and cols.get("body") == "FFFFFF",
     "detail": str({k: cols.get(k) for k in ("title", "body", "subtitle", "footer")})},
    {"check": "lint_contrast_uses_dark_bg", "ok": cz.get("contrast", {}).get("passed") is True and
     (cz.get("contrast", {}).get("details") or {}).get("background") == "#0B1F3A",
     "detail": json.dumps(cz.get("contrast", {}).get("details"), ensure_ascii=False)},
])

# ===========================================================================
# A22 soffice branch: fake soffice.cmd on PATH exercises the soffice path
# ===========================================================================
fake_dir = os.path.join(LT, "tools", "fake_soffice")
os.makedirs(fake_dir, exist_ok=True)
cmd_path = os.path.join(fake_dir, "soffice.cmd")
with open(cmd_path, "w", encoding="ascii") as f:
    f.write('@echo off\r\n"%s" "%s" %%7 %%6\r\n' % (PY, os.path.join(TESTS, "hook_render_pdf.py")))
w = prep_work("A22_soffice_branch")
o = os.path.join(OUT, "A22_soffice_branch")
if os.path.isdir(o):
    shutil.rmtree(o)
os.makedirs(o, exist_ok=True)
env = os.environ.copy()
env["WORK_DIR"] = w
env.pop("RENDER_HOOK", None)
env["PATH"] = fake_dir + os.pathsep + env.get("PATH", "")
p = subprocess.run([PY, os.path.join(V3S, "05_render_check.py"),
                    os.path.join(OUT, "..", "deck.pptx"), o, "--workdir", w],
                   capture_output=True, env=env, timeout=600)
out22 = (p.stdout or b"").decode("utf-8", "replace")
r22 = load(os.path.join(o, "render_report.json"), {})
record("A22_soffice_branch", [
    {"check": "render_ok", "ok": p.returncode == 0 and r22.get("status") == "rendered",
     "detail": "code=%s status=%s out=%s" % (p.returncode, r22.get("status"), out22[-160:])},
    {"check": "engine_is_soffice", "ok": r22.get("render_engine") == "soffice",
     "detail": str(r22.get("render_engine"))},
    {"check": "previews_created", "ok": bool(r22.get("previews_dir")) and os.path.isdir(r22.get("previews_dir") or ""),
     "detail": str(r22.get("previews_dir"))},
])

# ===========================================================================
# A23 no python-pptx (FORCE_PPTX_MIN) fallback builds a valid deck
# ===========================================================================
w = prep_work("A23_pptx_min")
o = os.path.join(OUT, "A23_pptx_min")
os.makedirs(o, exist_ok=True)
sp = os.path.join(w, "deck_spec.json")
save(sp, base_spec([
    {"id": 1, "role": "content", "title": "无 python-pptx 回退", "title_src": "p.1",
     "bullets": [{"text": "标准库 pptx_min 回退构建", "level": 0, "src": "p.1"}],
     "note": "回退构建测试"},
]))
c1, out23 = run("04_deck_build.py", [sp, TPL, os.path.join(o, "deck.pptx"), w], w,
                env_extra={"FORCE_PPTX_MIN": "1"})
bl23 = load(os.path.join(w, "build_log.json"), {})
record("A23_pptx_min", [
    {"check": "build_ok", "ok": c1 == 0 and os.path.exists(os.path.join(o, "deck.pptx")), "detail": str(c1) + out23[-160:]},
    {"check": "backend_min", "ok": bl23.get("backend") == "pptx_min", "detail": str(bl23.get("backend"))},
    {"check": "inheritance_recorded_false", "ok": bl23.get("inheritance") is False,
     "detail": str(bl23.get("inheritance"))},
])

# ===========================================================================
# A24 --no-previews skips pdftoppm but keeps rendered report from existing PDF
# ===========================================================================
w = prep_work("A24_no_previews")
o = os.path.join(OUT, "A24_no_previews")
if os.path.isdir(o):
    shutil.rmtree(o)
os.makedirs(o, exist_ok=True)
os.makedirs(w, exist_ok=True)
c, out24 = run("05_render_check.py", [os.path.join(OUT, "..", "deck.pptx"), o, "--workdir", w,
                                      "--pdf", os.path.join(OUT, "..", "deck.pdf"), "--no-previews"], w, hook=False)
r24 = load(os.path.join(o, "render_report.json"), {})
record("A24_no_previews", [
    {"check": "render_ok", "ok": c == 0 and r24.get("status") == "rendered", "detail": "code=%s status=%s" % (c, r24.get("status"))},
    {"check": "engine_external_pdf", "ok": r24.get("render_engine") == "external_pdf", "detail": str(r24.get("render_engine"))},
    {"check": "previews_skipped", "ok": r24.get("previews_dir") is None and not os.path.isdir(os.path.join(o, "pages")),
     "detail": str(r24.get("previews_dir"))},
])

# ===========================================================================
# A25 pypdf figure fallback (no PyMuPDF): content-stream bbox + saved images
# ===========================================================================
w = os.path.join(WORK, "A25_pypdf_figures")
if os.path.isdir(w):
    shutil.rmtree(w)
os.makedirs(w, exist_ok=True)
c, out25 = run("02_pdf_inventory.py", [os.path.join(LT, "paper.pdf"), w, "--no-previews"], w, hook=False)
r25 = load(os.path.join(w, "pdf_report.json"), {})
figs25 = r25.get("figures") or []
has_fitz = False
try:
    import fitz  # noqa: F401
    has_fitz = True
except Exception:
    has_fitz = False
if not has_fitz:
    figs_pypdf = [f for f in figs25 if f.get("source") == "pypdf"]
    record("A25_pypdf_figures", [
        {"check": "02_ran", "ok": c == 0, "detail": str(c)},
        {"check": "extraction_fallback", "ok": r25.get("figure_extraction") == "pypdf_fallback",
         "detail": str(r25.get("figure_extraction"))},
        {"check": "figures_with_pages_bbox", "ok": sorted(f.get("page") for f in figs_pypdf) == [3, 4]
         and all(f.get("bbox") and f.get("bbox")[2] > f.get("bbox")[0] for f in figs_pypdf),
         "detail": json.dumps([(f.get("page"), f.get("bbox")) for f in figs_pypdf])[:240]},
        {"check": "images_saved", "ok": r25.get("figures_saved", 0) >= 2 and
         all(os.path.exists(os.path.join(w, "figures", f.get("file") or "")) for f in figs_pypdf),
         "detail": "saved=%s files=%s" % (r25.get("figures_saved"), [f.get("file") for f in figs_pypdf])},
    ])
else:
    record("A25_pypdf_figures", [{"check": "fitz_present_skip", "ok": True,
                                   "detail": "PyMuPDF present; pypdf fallback not exercised"}])

# ===========================================================================
# A26 CJK font capability probe (renamed fonts without CJK filename hints)
# ===========================================================================
sys.path.insert(0, V3S)
import layout_metrics as lm  # noqa: E402
eng = lm.MetricsEngine(workdir=SRC_WORK)
cjk_src = r"C:\Windows\Fonts\simsun.ttc"
lat_src = r"C:\Windows\Fonts\arial.ttf"
cjk_dst = os.path.join(LT, "unknown_cjk_font.png.ttf")
lat_dst = os.path.join(LT, "unknown_latin_font.png.ttf")
if os.path.exists(cjk_src) and os.path.exists(lat_src):
    shutil.copyfile(cjk_src, cjk_dst)
    shutil.copyfile(lat_src, lat_dst)
    cjk_ok = eng._font_cjk_capable(cjk_dst)
    lat_ok = eng._font_cjk_capable(lat_dst)
    res_ea = eng.resolve_family("Noto Sans SC", "ea")
    record("A26_cjk_probe", [
        {"check": "renamed_cjk_detected", "ok": cjk_ok is True, "detail": str(cjk_ok)},
        {"check": "latin_rejected", "ok": lat_ok is False, "detail": str(lat_ok)},
        {"check": "ea_resolution_cjk_ok", "ok": res_ea.get("cjk_ok") is True,
         "detail": json.dumps(res_ea, ensure_ascii=False)[:200]},
    ])
    try:
        os.remove(cjk_dst)
        os.remove(lat_dst)
    except Exception:
        pass
else:
    record("A26_cjk_probe", [{"check": "windows_fonts_absent_skip", "ok": True, "detail": "no simsun/arial"}])

# ===========================================================================
out_path = os.path.join(TESTS, "test_report_v3.json")
summary = {"passed": sum(1 for r in results if r["passed"]), "total": len(results),
           "cases": results}
save(out_path, summary)
print("TEST_REPORT %s  passed=%d/%d" % (out_path, summary["passed"], summary["total"]))
