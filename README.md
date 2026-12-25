# academic-deck-builder（v5.0.0）

把研究材料（论文 PDF、图、可选旧 deck）变成**真正套用指定模板**的可编辑学术 PPT，并交付
渲染件与逐页证据映射。v5 在 v4（本地验证，未提交平台）基础上按顺序补齐五项边界（本地验证，
未提交平台）：**真实 LibreOffice 行高校准与渲染校验、base-Agent 对照评测工具与预注册规则、
矢量/扫描图按题注裁剪回退、渐变/图片/版式级背景解析、原生多行表头与合并单元格表格**。

- **真实字体度量**（`layout_metrics.py`）：字体文件索引 + fc-match + CJK 字宽探针（U+4E2D 实测）
  → Pillow/FreeType 实测字符宽度，按真实占位符宽度计算换行与块高；
- **规则化版式计划**（`layout_planner.py`）：标题 28→24→20pt 阶梯（≤3 行）、正文 2pt 阶梯至地板
  [14,12,12]、`FIT_RATIO=0.92` 留渲染余量、多图 1×2 / 2×2 grid、规则号可查；
- **构建**（`04_deck_build.py`）：真实母版/版式/占位符继承；`cover` 真裁切（crop_left/right/top/bottom）；
  中英双字体 run；字体缺失/无 CJK 覆盖回退并记录；文字/页脚颜色跟随母版/版式背景（浅底 dk1 / 深底 lt1，
  WCAG 对比度兜底；支持渐变/图片背景的均值与样本最坏对比度）；**原生可编辑表格**（多行表头、
  合并单元格、对齐、自动字号/行高估算与 `table_may_overflow` 提示、表头 accent1）；保存后回填模板
  master/layout `<p:bg>`（含图片关系与媒体）以免 python-pptx 丢失背景；`build_log.json` schema 2.0 +
  每页 `background`/`colors`；
- **渲染实测**（`05_render_check.py`）：soffice → PDF → PNG；`pdftotext -bbox` 越界/版心溢出；
  逐页 token 覆盖率 ≥0.98；图片 bbox（fitz/pypdf 回退）；notes 回读；`violations[]`；预测-实测偏差；
  `--pdf` 复用、`--no-previews` 中间轮省时；每次 soffice 使用输出目录独立 profile 避免锁冲突；
- **自动修复循环**（`08_repair_loop.py`）：R1 缩字 → **R2 紧凑 11/10/10pt（最大页数时）** →
  R3 拆页，最多 2 轮，每轮 before/after 落盘；仅 overflow/margin 类触发缩字/紧凑/拆页
  （text_missing 等非版式类 violation 不误修）；拆页受 `--max-slides`/case.json
  `slide_count` 硬约束；未收敛如实标 unresolved；
- **全册一致性 lint**（`07_consistency_lint.py`）：12 项检查（继承链、标题位置、页脚/页码、
  字号地板、latin+ea、空占位符、图片比例、WCAG 对比度按模板背景、notes 等）；
- **证据映射**（`06_evidence_map.py`）：claim+src、`figures[]` 多图双向一致、表格单元格 claim、
  数字全文比对、**按页定位核对**（支持 `p.N` / `pp.M-N` / 逗号列表 / `第N页`；数字必须出现在
  src 所指页；中文页文本覆盖率；`src_checks` 汇总）；页面文本不可靠/覆盖率低时降级为
  `warnings`（不阻断 success），`09` 在 result.json 输出 `evidence_warnings`；
- **论文图表盘点**（`02_pdf_inventory.py`）：有 PyMuPDF 时用其 bbox/抽取；无 PyMuPDF 时用 pypdf
  解析页面内容流（q/Q/cm + Do）计算放置 bbox、保存图片（`figure_extraction=pypdf_fallback`）；
  对矢量图或扫描/混合页，按 `Fig./Figure/图 N` 题注位置从 150dpi 页面 PNG 裁切（`source=page_crop`、
  `needs_review=true`、`confidence=0.5`）；整页图片视为背景排除出 figures，已有真实图片的页面跳过裁切；
- **CJK 字体探针**（`layout_metrics.py`）：文件名/族名提示 + U+4E2D 字宽实测，避免把拉丁字体的
  .notdef 宽度当 CJK；`ensure_pptx` pip 安装快速失败（35s 默认，可配 `PPTX_NO_PIP=1`）；
- **一键收尾**（`09_finalize.py`）：编排 度量→规划→修复→终检→lint→证据映射，自动复制产物并
  生成 result.json（含 output_contract 全部键、case_id、slide_count 校验、status/uncertainty/
  change_log、各阶段耗时）。

## 目录

```
SKILL.md          Agent 执行流程与硬性规则（入口）
METHOD.md         公式、规则号、阈值、schema、已知限制
SUBMISSION.md     作品说明：任务价值、用法、增益对照
BENCHMARK.md      本地合成 B0/B1/B2 对照（非官方结果）
AGENT_BENCHMARK.md base-Agent 配对评测协议与预注册评分规则（本地无 base API，未伪造结果）
EXAMPLE.md        最小调用示例（示意输出）
CHANGE_LOG.md     版本记录（v5.0.0 / v4.0.0 / v3.0.0 / v2.0.0 / v0.1.0）
references/
  STEPWISE.md     v3 详细分步调试/手工修复流程（默认不需要读）
  CALIBRATION.md  真实 LibreOffice 26.8 行高校准与残余风险
scripts/
  01_env_probe.py        环境/字体/工具探测
  02_pdf_inventory.py    论文逐页文本（含单页全文 text）+ 图表清单
  03_template_inspect.py 模板版式/占位符/主题
  layout_metrics.py      真实字体度量
  layout_planner.py      规则化版式计划
  04_deck_build.py       构建 deck + 原生表格 + build_log（schema 2.0 + 模板背景色）
  04b_deck_adapt.py      旧 deck → deck_spec 骨架（title/subtitle/多图 figures[]）
  05_render_check.py     渲染 + PDF bbox/token/notes 实测 + violations（--pdf/--no-previews/RENDER_HOOK）
  06_evidence_map.py     证据映射 + 页级定位核对（C2）+ figures[] 多图
  07_consistency_lint.py 全册一致性 lint（12 项，对比度按模板背景）
  08_repair_loop.py      渲染实测驱动的自动修复循环（类型分流 + max-slides 硬约束）
  09_finalize.py         一键收尾：全流程编排 + 产物复制 + result.json
  common.py / pptxlib.py / pptx_min.py  共享工具与后端
tests/                  仓库内测试与基准（v3 资产；v5 测试在本地工作区
                        `bohrium/local-test/run_v5_tests.py`，不进入提交包）
LICENSE                  MIT
requirements.txt         python-pptx / Pillow / pypdf（tests 另需 matplotlib）
```

## 快速开始（在 Skill 环境中）

```bash
S=/skills/weekly-skill/scripts
python3 $S/01_env_probe.py /app/work
python3 $S/02_pdf_inventory.py /input/paper.pdf /app/work
python3 $S/03_template_inspect.py /input/tpl.pptx /app/work
# Agent 写 /app/work/mainline.json 与 /app/work/deck_spec.json
python3 $S/09_finalize.py /input/case.json /app/work/deck_spec.json /input/tpl.pptx /app/output /app/work
# 读 /app/output/result.json；按 evidence_map.json 的 CHECK issue 只改 deck_spec 对应页后重跑 09
```
分步排障时才运行 04/05/08/07/06；09 内部执行同一套脚本（metrics→planner→08→05→07→06）。

## 依赖与降级

- 必需：Python 3（标准库）。
- 推荐：`python-pptx`（真实模板继承）、`Pillow`（真实字体度量）、`pypdf`（PDF 页数 + 无 PyMuPDF
  时的图抽取回退）、`soffice` + poppler（`pdftotext`/`pdftoppm`/`pdffonts`）、`fc-match`
  （Linux 字体解析）、`PyMuPDF`（图片 bbox 检查，可选）。
- 缺失时逐项降级并如实记录：无 python-pptx → pptx_min 兜底（无模板继承/备注，标 deviation）；
  无 Pillow → 经验字符宽（heuristic）；无 soffice → `render_unavailable`（不伪造预览）；
  无 pdffonts → 字体替换检查跳过并写 issues；无 PyMuPDF → pypdf 内容流图抽取回退
  （bbox 来自 q/cm/Do 矩阵；若仍失败则 figures=0 并在报告记 none）。

## 验证状态

- 本地合成主案例（8 页，经 09_finalize）：`status=success`、渲染 8/8、violations=0、
  token 覆盖率 1.0、lint 12/12、evidence issues=0（28 claims 全部完成页级核对、numbers_missing=0）、
  预测-实测行跨度误差 0.1%。
- v5 测试 A7–A34：**27/27 通过**（v4 22 项全回归 + A30 真实 LibreOffice 渲染与行跨度校验 +
  A31 矢量/混合扫描页题注裁切 + A32 渐变/图片/版式级背景 + A33 多行表头与合并单元格 +
  A34 图片占位符清理）。Agent 从零试跑：mock 8/8 `FINALIZE_SUCCESS`（15.8s）、
  矢量+渐变 5/5 `FINALIZE_SUCCESS`（10.5s），人工检查渲染页无溢出/截断。
- 真实 LibreOffice 校准：Windows LibreOffice 26.8.4.1 实测 14/18/20/24pt 行距因子均为 **1.20×字号**，
  段落 pitch 实测 31.2pt vs 模型 31.92pt（偏保守），真实 soffice 渲染 0 violations；数据见
  `references/CALIBRATION.md` 与 `bohrium/local-test/calibration_soffice.json`。Ubuntu GitHub
  Actions 首轮预检通过（53s，14/14，真实 Linux soffice）；平台隐藏案例/字体仍未知。
- 本地平台目录预检：`platform_preflight.py` 在隔离目录（`skills/weekly-skill`、`input`、
  `work`、`output`）用真实 Windows soffice 跑通 01→02→03→`09_finalize`，14/14 项通过，
  `status=success`、8 页、0 violations，并验证无渲染器诚实降级与 `FORCE_PPTX_MIN` 兜底。
- GitHub：v5.0.0 已推送至 `8731030lu/academic-deck-builder`（main 与 tag `v5.0`）；
  Ubuntu GitHub Actions 工作流 `.github/workflows/linux-ci.yml` 已启用并通过首轮预检
  （run 51739286431，53s）：真实 Linux LibreOffice + poppler + Noto CJK 下
  `PREFLIGHT_OK 14/14`、`status=success`、8 页、0 violations；模板仍保留在
  `ci/linux-ci.yml.template` 供本地复现。
- 历史：v3 平台 attempt 172242 得分 71.0/100（partial）；v1 69.67、v2 72.0。v4/v5 仅本地验证，
  **未提交平台**；真实 base-Agent 对照实验未执行（仅提供协议与已通过合成自测的
  `compare_agents.py`，naive baseline 不冒充 base Agent）。
- 复现：本地 v5 套件 `python bohrium/local-test/run_v5_tests.py`（26 项，Windows + PowerPoint COM
  与真实 LibreOffice；报告 `test_report_v5.json`）；校准 `python bohrium/local-test/calibrate_soffice.py`；
  配对评测管线自测 `python bohrium/gh-stage/tests/compare_agents.py --selftest`。仓库内 v3 测试见
  `tests/README.md`，`python tests/benchmark.py` 复现 B0 朴素 vs 当前 Skill 的合成对照。
- v2 测试 A7–A16 9/9（历史记录），B0/B1/B2 本地对照见 `BENCHMARK.md`。
- 平台官方评分：v1 69.67/100（partial）；v2 72.0/100（partial）；v3 已提交 attempt 172242
  （2026-12-20，最终 **71.0/100 partial**，配额 used=3/5）；v4/v5 未提交。
