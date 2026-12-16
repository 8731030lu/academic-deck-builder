# academic-deck-builder（v2.0.0）

把研究材料（论文 PDF、图、可选旧 deck）变成**真正套用指定模板**的可编辑学术 PPT，并交付
渲染件与逐页证据映射。v2 在 v1 基础上前进到「**可度量、可实测、可自动修复**」：

- **真实字体度量**（`layout_metrics.py`）：字体文件索引 + fc-match → Pillow/FreeType 实测字符宽度，
  按真实占位符宽度计算换行与块高；
- **规则化版式计划**（`layout_planner.py`）：标题 28→24→20pt 阶梯（≤3 行）、正文 2pt 阶梯至地板
  [14,12,12]、多图 1×2 / 2×2 grid、规则号可查；
- **构建**（`04_deck_build.py`）：真实母版/版式/占位符继承；`cover` 真裁切（crop_left/right/top/bottom）；
  中英双字体 run；字体缺失/无 CJK 覆盖回退并记录；`build_log.json` schema 2.0；
- **渲染实测**（`05_render_check.py`）：soffice → PDF → PNG；`pdftotext -bbox` 越界/版心溢出；
  逐页 token 覆盖率 ≥0.98；图片 bbox（fitz）；notes 回读；`violations[]`；预测-实测偏差；
- **自动修复循环**（`08_repair_loop.py`）：R1 缩字 → R3 拆页，最多 2 轮，每轮 before/after 落盘，
  未收敛如实标 unresolved；
- **全册一致性 lint**（`07_consistency_lint.py`）：12 项检查（继承链、标题位置、页脚/页码、
  字号地板、latin+ea、空占位符、图片比例、WCAG 对比度、notes 等）；
- **证据映射**（`06_evidence_map.py`）：claim+src、图号双向一致、数字与论文比对、并入实测/lint 结果。

## 目录

```
SKILL.md          Agent 执行流程与硬性规则（入口）
METHOD.md         公式、规则号、阈值、schema、已知限制
SUBMISSION.md     作品说明：任务价值、用法、增益对照
BENCHMARK.md      本地合成 B0/B1/B2 对照（非官方结果）
EXAMPLE.md        最小调用示例（示意输出）
CHANGE_LOG.md     版本记录（v2.0.0 / v0.1.0）
scripts/
  01_env_probe.py        环境/字体/工具探测
  02_pdf_inventory.py    论文逐页文本 + 图表清单
  03_template_inspect.py 模板版式/占位符/主题
  layout_metrics.py      真实字体度量
  layout_planner.py      规则化版式计划
  04_deck_build.py       构建 deck + build_log（schema 2.0）
  04b_deck_adapt.py      旧 deck → deck_spec 骨架
  05_render_check.py     渲染 + PDF bbox/token/notes 实测 + violations
  06_evidence_map.py     证据映射与最终校验
  07_consistency_lint.py 全册一致性 lint（12 项）
  08_repair_loop.py      渲染实测驱动的自动修复循环
  common.py / pptxlib.py / pptx_min.py  共享工具与后端
```

## 快速开始（在 Skill 环境中）

```bash
S=/skills/weekly-skill/scripts
python3 $S/01_env_probe.py /app/work
python3 $S/02_pdf_inventory.py /input/paper.pdf /app/work
python3 $S/03_template_inspect.py /input/tpl.pptx /app/work
# Agent 写 /app/work/mainline.json 与 /app/work/deck_spec.json
python3 $S/layout_metrics.py /app/work/deck_spec.json /app/work/metrics_report.json /app/work/template_report.json
python3 $S/layout_planner.py /app/work/deck_spec.json /app/work/template_report.json /app/work/layout_plan.json
python3 $S/04_deck_build.py /app/work/deck_spec.json /input/tpl.pptx /app/output/deck.pptx /app/work
python3 $S/05_render_check.py /app/output/deck.pptx /app/output
python3 $S/08_repair_loop.py /app/work/deck_spec.json /input/tpl.pptx /app/output/deck.pptx /app/work
python3 $S/07_consistency_lint.py /app/output/deck.pptx /app/work
python3 $S/06_evidence_map.py /app/work/mainline.json /app/work/deck_spec.json \
  /app/work/build_log.json /app/output/render_report.json /app/output/evidence_map.json \
  /app/work/pdf_report.json
```

## 依赖与降级

- 必需：Python 3（标准库）。
- 推荐：`python-pptx`（真实模板继承）、`Pillow`（真实字体度量）、`pypdf`（PDF 页数）、
  `soffice` + poppler（`pdftotext`/`pdftoppm`/`pdffonts`）、`fc-match`（Linux 字体解析）、
  `PyMuPDF`（图片 bbox 检查，可选）。
- 缺失时逐项降级并如实记录：无 python-pptx → pptx_min 兜底（无模板继承/备注，标 deviation）；
  无 Pillow → 经验字符宽（heuristic）；无 soffice → `render_unavailable`（不伪造预览）；
  无 pdffonts → 字体替换检查跳过并写 issues；无 PyMuPDF → 图片 bbox 跳过。

## 验证状态

- 本地合成主案例（8 页）：渲染 8/8、violations=0、token 覆盖率 1.0、lint 12/12、
  evidence issues=0、预测-实测行跨度误差 0.1%。
- 对抗用例 A7–A16：9/9 通过（长标题阶梯、cover 裁切、多图网格、字体回退、低对比度拦截、
  无渲染器诚实降级、数字错配拦截、两轮拆页收敛、中/英/多要点精度 0.00–0.08%）。
- B0/B1/B2 本地对照见 `BENCHMARK.md`。
- 平台官方评分：v1 为 69.67/100（outcome=partial）；v2 尚未提交。
