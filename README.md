# academic-deck-builder（v6.0.0，候选）

把研究材料（论文 PDF、图、可选旧 deck）变成**真正套用指定模板**的可编辑学术 PPT，并交付
渲染件与逐页证据映射。v6 以 v4 脚本为基线（保留 v3 平台最高分路线的全部安全机制），
**恢复旧 deck 适配为显式主路径**并新增 `spec_preflight.py` 预校验；同时保留 v4 的减负入口、
8% 渲染余量、紧凑重排、证据 warning/issue 分层、原生表格与背景感知。**v6 仅完成本地与真实材料
验证，尚未提交平台；v6 已推送 GitHub `v6-candidate` 分支并通过 Ubuntu Actions CI（真实 soffice）；
v3 平台评分快照保持原样。**

- **真实字体度量**（`layout_metrics.py`）：字体文件索引 + fc-match + CJK 字宽探针（U+4E2D 实测）
  → Pillow/FreeType 实测字符宽度，按真实占位符宽度计算换行与块高；
- **规则化版式计划**（`layout_planner.py`）：标题 28→24→20pt 阶梯（≤3 行）、正文 2pt 阶梯至地板
  [14,12,12]、`FIT_RATIO=0.92` 留渲染余量、多图 1×2 / 2×2 grid、规则号可查；
- **构建**（`04_deck_build.py`）：真实母版/版式/占位符继承；`cover` 真裁切（crop_left/right/top/bottom）；
  中英双字体 run；字体缺失/无 CJK 覆盖回退并记录；文字/页脚颜色跟随模板母版背景亮度（浅底
  dk1 / 深底 lt1，WCAG 对比度兜底）；**原生可编辑表格**（表头 accent1、自动字号、与 bullet 共存）；
  `build_log.json` schema 2.0 + colors/background；
- **渲染实测**（`05_render_check.py`）：soffice → PDF → PNG；`pdftotext -bbox` 越界/版心溢出；
  逐页 token 覆盖率 ≥0.98；图片 bbox（fitz/pypdf 回退）；notes 回读；`violations[]`；预测-实测偏差；
  `--pdf` 复用、`--no-previews` 中间轮省时；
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
- **CJK 字体探针**（`layout_metrics.py`）：文件名/族名提示 + U+4E2D 字宽实测，避免把拉丁字体的
  .notdef 宽度当 CJK；`ensure_pptx` pip 安装快速失败（35s 默认，可配 `PPTX_NO_PIP=1`）；
- **旧 deck 适配与预校验（v6）**：`SKILL.md` 显式检查 `case.json` 的 `existing_deck` 字段并走
  `04b_deck_adapt.py` 分支（`meta.adapted`/`source_existing_deck`/`adapt_map.json` 证据链）；
  `spec_preflight.py` 在 09 前校验页数=目标、role、title_src、bullet src、notes、图片文件、表格结构、
  旧 deck 是否遗漏适配；输出 `SPEC_PREFLIGHT_OK/FAIL` 与机器可读报告；
- **一键收尾**（`09_finalize.py`）：编排 度量→规划→修复→终检→lint→证据映射，自动复制产物并
  生成 result.json（含 output_contract 全部键、case_id、slide_count 校验、status/uncertainty/
  change_log、各阶段耗时）。

## 目录

```
SKILL.md          Agent 执行流程与硬性规则（入口）
METHOD.md         公式、规则号、阈值、schema、已知限制
SUBMISSION.md     作品说明：任务价值、用法、增益对照
BENCHMARK.md      本地合成 B0/B1/B2 对照（非官方结果）
EXAMPLE.md        最小调用示例（示意输出）
CHANGE_LOG.md     版本记录（v6.0.0 候选 / v4.0.0 / v3.0.0 / v2.0.0 / v0.1.0）
references/
  STEPWISE.md     v3 详细分步调试/手工修复流程（默认不需要读）
scripts/
  01_env_probe.py        环境/字体/工具探测
  02_pdf_inventory.py    论文逐页文本（含单页全文 text）+ 图表清单
  03_template_inspect.py 模板版式/占位符/主题
  layout_metrics.py      真实字体度量
  layout_planner.py      规则化版式计划
  04_deck_build.py       构建 deck + 原生表格 + build_log（schema 2.0 + 模板背景色）
  04b_deck_adapt.py      旧 deck → deck_spec 骨架（title/subtitle/多图 figures[]，绝对路径）
  spec_preflight.py      09 前 spec/旧 deck 适配预校验（errors=0 才允许收尾）
  05_render_check.py     渲染 + PDF bbox/token/notes 实测 + violations（--pdf/--no-previews/RENDER_HOOK）
  06_evidence_map.py     证据映射 + 页级定位核对（C2）+ figures[] 多图
  07_consistency_lint.py 全册一致性 lint（12 项，对比度按模板背景）
  08_repair_loop.py      渲染实测驱动的自动修复循环（类型分流 + max-slides 硬约束）
  09_finalize.py         一键收尾：全流程编排 + 产物复制 + result.json
  common.py / pptxlib.py / pptx_min.py  共享工具与后端
tests/
  make_test_assets.py    合成模板/论文/图/case（matplotlib + python-pptx，写入 tests/assets）
  run_tests.py           自举 + A7–A26 回归/对抗测试（Windows PowerPoint COM 渲染夹具）
  benchmark.py           B0 朴素 vs 当前 Skill 本地合成对照（非官方）
  hook_render_pdf.py / render_pdf_com.ps1  本地 RENDER_HOOK（COM 导出 PDF）
  fixtures/              mainline.json / deck_spec.json（合成主案例）
  README.md              测试与 bench 运行说明
LICENSE                  MIT
requirements.txt         python-pptx / Pillow / pypdf（tests 另需 matplotlib）
```

## 快速开始（在 Skill 环境中）

```bash
S=/skills/weekly-skill/scripts
python3 $S/01_env_probe.py /app/work
python3 $S/02_pdf_inventory.py /input/paper.pdf /app/work
python3 $S/03_template_inspect.py /input/tpl.pptx /app/work
# 若 case.json 有 existing_deck/start_deck/starting_deck_pptx 等：先运行 04b_deck_adapt.py，再在骨架上补 src/role
# python3 $S/04b_deck_adapt.py /input/existing.pptx /app/work
# Agent 写 /app/work/mainline.json 与 /app/work/deck_spec.json
python3 $S/spec_preflight.py /input/case.json /app/work/deck_spec.json --workdir /app/work
python3 $S/09_finalize.py /input/case.json /app/work/deck_spec.json /input/tpl.pptx /app/output /app/work
# 读 /app/output/result.json；按 evidence_map.json 的 CHECK issue 只改 deck_spec 对应页后重跑 09
```
分步排障时才运行 04/05/08/07/06；09 内部执行同一套脚本（metrics→planner→08→05→07→06）。
旧 deck 适配时 09 会把 `adapt_map.json`、`deck_spec.adapted.json`、`spec_preflight_report.json`
复制到输出目录，并在 `result.json` 记录 `main_result.adapted/adapt_map`。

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
- v6 测试 A7–A32：**25/25 通过**（v4 22 项全回归 + A30 spec preflight 正/反例 + A31 旧 deck
  `04b→preflight→09` 端到端成功 + A32 真实 Attention 论文/真实模板端到端成功）。
- 真实材料验证（手工、真实 LibreOffice 26.8）：`Attention Is All You Need` 15 页 PDF + 模板
  9 页 deck，09 `FINALIZE_SUCCESS`（9/9、lint 12/12、0 violations、0 evidence issues，
  27 claims 全部页级核对、19 个数字核对、0 missing）；旧 deck 适配 3 页案例 09
  `FINALIZE_SUCCESS`（3/3、`adapted=true`、`adapt_map.json`/`deck_spec.adapted.json` 已复制）。
- v4 历史：A7–A29 22/22；v4 仅本地验证未提交。v3 历史：A7–A26 19/19；平台 attempt 172242
  得分 71.0/100（partial）。v5.0.1 平台 attempt 181180 得分 69.3333（partial，较 v2/v3 下降），
  因此 v6 回到 v4/v3 最高分基线并恢复旧 deck 主路径；**v6 未提交平台**，已推送 GitHub
  `v6-candidate` 分支并通过 Ubuntu Actions CI（run `51952771665`，真实 soffice，普通+旧 deck
  clean-room 与 platform_preflight 均通过），真实基础 Agent 对照实验仍是未验证边界。
- 仓库内复现：`python tests/make_test_assets.py && python tests/run_tests.py`（Windows +
  PowerPoint COM；详见 `tests/README.md`）；`python tests/benchmark.py` 复现 B0 朴素 vs
  当前 Skill 的合成对照（输出 `tests/_bench/bench_summary.json`）。
- v2 测试 A7–A16 9/9（历史记录），B0/B1/B2 本地对照见 `BENCHMARK.md`。
- 平台官方评分：v1 69.67/100（partial）；v2 72.0/100（partial，当前最高）；v3 已提交 attempt
  172242（2026-12-20，最终 **71.0/100 partial**）；v5.0.1 已提交 attempt 181180
  （2026-12-26，最终 **69.3333/100 partial**，harbor_errors=0）；配额 used=4/5；**v6 未提交**。
