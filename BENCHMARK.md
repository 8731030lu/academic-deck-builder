# BENCHMARK.md — B0/B1/B2 本地增益对照（非官方结果）

> 本文件是**本地合成案例**的对照实验，不是平台官方评分，也不代表其他案例/机器的绝对值。
> B0/B1/B2 历史表使用同一 PowerPoint COM 渲染夹具与同一份 05/07 解析器；脚本化运行不调用 LLM，
> 因此**模型请求数未实测**（SKILL.md 自约束单案例 ≤12 次）；表中仅记录脚本+渲染耗时。
> v5 已另做真实 LibreOffice 26.8 行高校准（见第 5 节与 `references/CALIBRATION.md`），
> 但不改动历史 B0/B1/B2 数字。

## 1. 条件与构造（同一 case、同一模板、同一渲染环境）

案例：7 页合成 deck_spec，含 1 页长标题（58 字，9in 宽占位符）、1 页 16:9 宽图 `fit=cover`
（在 1.11 宽高比容器内）、1 页四图网格、1 页 3 条 500+ 字超长 bullet，其余为封面/提纲/结束页。

| 条件 | 构造 |
|-|-|
| **B0 朴素基线** | 纯 python-pptx 默认模板（4:3），固定 28pt 标题 / 16pt 正文，图片按 5×3.5in 硬拉伸，无页脚/页码/备注/模板继承 |
| **B1 v1 Skill** | 提交版 v1 `04_deck_build.py` 构建（真实模板继承、等比 contain、经验字符宽度缩字至地板、无标题适配/多图/cover 裁切/修复循环）+ 同一渲染 |
| **B2 v2 Skill** | `08_repair_loop.py` 驱动 v2 `04`+`05`（真实字体度量、标题阶梯、cover 裁切、多图 grid、渲染实测、R1/R3 修复循环，最多 2 轮）+ `07` lint |

## 2. 结果（`bohrium/local-test/bench/bench_raw.json`）

| 指标 | B0 朴素 | B1 v1 Skill | B2 v2 Skill |
|-|-|-|-|
| 页面尺寸 16:9（模板一致） | 否（4:3） | 是 | 是 |
| 最终页数 | 7 | 7 | 9（拆分 2 页） |
| 模板版式使用数 | 1（默认空白） | 4 | 4 |
| 图片总数 | 2 | 1（四图网格丢失） | 5 |
| 图片拉伸失真数（比例误差 >1%） | 2 | 0 | 0 |
| 有 cover 裁切的图片数 | 0 | 0 | 2 |
| 标题溢出页数（按真实度量判定） | 1 | 1 | 0 |
| 来源页脚页数 | 0 | 5 | 7 |
| 页码页数 | 0 | 6 | 8 |
| 讲稿备注页数 | 0 | 7 | 9 |
| 渲染 violations 总数 | 3（出页 1 + 文本缺失 2） | 0 | 0 |
| 未解决溢出（build_log overflow 页） | 0（无日志） | 1 | 0 |
| 最大文本 bbox 底边（页高 540pt） | 539.3pt | 540.6pt（触页边/被裁） | 526.2pt |
| 最低 token 覆盖率 | 0.569 | 0.981 | 1.000 |
| 全册 lint 通过 | 6/12（50%） | 11/12（92%） | 12/12（100%） |
| lint 失败项 | slide_count_match, runs_have_ea_latin, picture_aspect, footer_presence, footer_presence_pagenum, notes_present | no_empty_placeholders | — |
| 修复轮次（修复循环） | 0 | 0 | 2 轮 R3-SPLIT（3 次构建+渲染） |
| 脚本+渲染耗时（本机） | 构建 1.0s + 渲染 10.6s | 构建 2.3s + 渲染 10.4s | 53.6s（含 3 次构建+渲染+pdftoppm） |

说明：
- **B1 的渲染 violations 为 0 但不代表无问题**：其 `build_log` 记录第 6 页
  `overflow_remains: est_h_in=8.46 > box_h_in=4.95`，渲染文本底边到 540.6pt（页高 540pt）
  被页边裁切；v1 没有 `box_xywh_in` 供 v2 05 做版心溢出判定，也没有修复循环。B2 在同样位置
  经两轮 R3-SPLIT 拆为 3 页，9 页全部 0 violations、token 覆盖率 1.0。
- **B1 lint 唯一失败项 `no_empty_placeholders`** 是 v1 封面 `Subtitle` 占位符被 `ph_kind` 误判为
  title 导致的空占位符残留；v2 已修（SUBTITLE 先于 TITLE 判定）。
- **B2 的 2 个 cover 裁切**：长图页 cover 在 1.11 容器中左右各裁 0.1876；四图网格中 `fit=cover`
  的一张同样带裁切；所有图片 `aspect_ratio_error=0`，lint `picture_aspect` 通过。
- **耗时**：B2 的 53.6s 包含 3 轮完整构建+COM 渲染（每轮约 15s，其中 COM 渲染约 10s）+ 预览
  PNG 生成；脚本本身（不含渲染）单轮约 1–2s。B1 单轮 12.7s 说明修复循环的额外成本主要是
  渲染次数；无渲染器时 08 检测到 render_unavailable 立即停止，不空转。
- **公平性**：B0/B1/B2 用同一输入 spec、同一模板文件、同一渲染夹具、同一解析器与 lint；
  B1 使用 v1 实际提交脚本（`submission/scripts/04_deck_build.py`），未做人为削弱。

## 3. 复现方式（本地工作区，非提交包内容）

- 生成与渲染：`python bohrium/local-test/run_benchmark.py`（B0/B1/B2 构建 + COM 渲染 + 05/07）；
- 汇总度量：`python bohrium/local-test/bench_summary.py` → `bench/bench_raw.json`；
- 原始产物：`bohrium/local-test/bench/{B0,B1,B2}/`（deck.pptx、deck.pdf、render_report.json、
  work/build_log.json、work/consistency_report.json；B2 另有 work/repair_log.json）。

## 4. v3（P0 补强）本地验证（不是重新跑 B0/B1/B2 对照）

v3 没有重写上面的 B0/B1/B2 表（数据为 v2 引擎产物，保持原样，不冒充 v3 数字）。v3 的本地
验证记录在 `bohrium/local-test/test_report_v3.json` 与 `bohrium/v3-validation-report.md`；
要点（非官方、本地合成）：
- 主案例 8 页经 `09_finalize.py` 一键收尾：status=success、lint 12/12、violations=0、
  evidence issues=0、src_checks page_checked=28 / numbers_missing=0、elapsed≈15.7s；
- A7–A26 共 19 项测试全过：A17 页级错引拦截、A18 finalize 契约、A19 max-slides 禁止拆页、
  A20 figures[] 多图证据、A21 深色模板 lt1 文字与深底对比度、A22 伪造 soffice 分支、
  A23 FORCE_PPTX_MIN、A24 --no-previews、A25 无 PyMuPDF 的 pypdf 图抽取回退、
  A26 CJK 字宽探针；A7–A16 保持通过。
- 仓库内可复现基准：`python tests/benchmark.py`（B0 朴素 vs 当前 Skill，同一 7 页合成 spec、
  同一模板、同一 PowerPoint COM 夹具、同一 05/07 解析；输出 `tests/_bench/bench_summary.json`）。
  本地 2026-12-20 一次运行（非官方、含 COM 热启动，耗时不可跨机比较）：B0 lint 6/12、
  picture_aspect 失败、min token coverage 0.569、render violations 3；Skill lint 12/12、
  5 图、2 张 cover 裁切、0 violations、min coverage 1.0、9 页（修复收敛）。
- 运行环境限制（本机无 LibreOffice/PyMuPDF）未改变：soffice 分支只验证了调用链，
  渲染夹具仍为 PowerPoint COM；真实容器字体/行距仍需平台复跑确认。

v4（本地，未提交）没有重跑平台或 B0/B1/B2 历史表；新增验证记录在
`bohrium/local-test/test_report_v4.json` 与 `bohrium/v4-validation-report.md`：A7–A29 22/22，
主案例 09 `FINALIZE_SUCCESS`（8/8 页、lint 12/12、0 violations、0 evidence issues）；
v4 的 SKILL 入口从 25.2KB 压到 8.9KB，规则变化集中在 FIT_RATIO 0.92、R2 紧凑、06 warning 分层、
原生表格与旧 deck 多图适配。

## 5. v5 边界补强与 base-Agent 对照协议（非官方、未提交）

- **真实 LibreOffice 校准**：Windows LibreOffice 26.8.4.1，真实 soffice 渲染 6 页校准 deck；
  14/18/20/24pt 行距因子均 **1.20×字号**，4 行跨度 0.90in=实测 0.90in，段落 pitch 模型 31.92pt
  vs 实测 31.2pt（模型保守 2.3%），0 violations；A30 通过。详细数据见 `references/CALIBRATION.md`
  与 `bohrium/local-test/calibration_soffice.json`。Linux 容器版本/字体集仍未测。
- **v5 功能/回归**：A7–A34 **27/27**；新增 A30 真实 soffice、A31 矢量/扫描题注裁切、
  A32 渐变/图片/版式背景、A33 多行表头/合并表格、A34 图片占位符清理；Agent 从零试跑
  mock 8/8（success，15.8s）与矢量+渐变 5/5（success，10.5s），均 lint 12/12、0 violations、
  0 evidence issues；主案例 09 `FINALIZE_SUCCESS`。
- **base-Agent 对照**：`AGENT_BENCHMARK.md` 给出预注册协议（同模型/同工具/同预算、≥3 次重复、
  median/IQR、85 分自动 + 15 分盲评）与 `tests/compare_agents.py`。该工具已通过合成自测
  （`SELFTEST_OK synthetic_base=80.75 synthetic_skill=85.00`，仅验证管线），但本地没有可调用的
  base Agent API/轨迹，**未运行真实 base-Agent 对照，不报告任何真实增益分数**；B0 naive baseline
  不冒充 base Agent。
