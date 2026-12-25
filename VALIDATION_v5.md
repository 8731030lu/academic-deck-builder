# v5 验证报告（五项边界补强 + Agent 端到端试跑；Windows/Ubuntu 本地验证，未提交平台）

日期：2026-12-25
基线：v4 本地 22/22、主案例 success；平台最新仍为 v3 attempt 172242（71.0/100，partial，配额 3/5）。
范围：按确认顺序完成五项——(1) 真实 LibreOffice 行高校准、(2) base-Agent 对照工具与预注册规则、
(3) 矢量/扫描图题注裁切回退、(4) 渐变/图片/版式级背景解析、(5) 复杂表格（多行表头与合并单元格）。
只做本地实现与验证；**v3 已评分快照保持不动**。

## 1. 改动清单

| 步骤 | 文件 | 改动 | 验证 |
|---|---|---|---|
| 1 真实 LibreOffice 校准 | `05_render_check.py`、`calibrate_soffice.py`、`references/CALIBRATION.md`、`run_v5_tests.py` | 安装 Windows LibreOffice 26.8.4.1；真实 soffice 渲染 6 页校准 deck，`pdftotext -bbox` 实测行距；05 增加 `SOFFICE_BIN` 与每输出目录独立 `-env:UserInstallation` profile；A30 校验 engine/页数/0 violations/线跨度容差 | 见下方实测表；A30 通过 |
| 2 base-Agent 对照 | `tests/compare_agents.py`（本地副本 `local-test/compare_agents.py`）、`AGENT_BENCHMARK.md` | 成对运行目录提取指标、85 分自动 rubric + 15 分盲评、median/IQR、JSON/Markdown 输出；合成自测；预注册同模型/同工具/同预算/≥3 次协议 | `SELFTEST_OK synthetic_base=80.75 synthetic_skill=85.00`（仅合成管线）；真实 base 未运行 |
| 3 矢量/扫描图回退 | `02_pdf_inventory.py` | `pdftotext -bbox` 聚类行定位 `Fig./Figure/图 N` 题注，从 150dpi 页面 PNG 裁切题注上方区域；整页图（>75%）记 `full_page_images` 排除出 figures；已有真实图片页跳过；输出 `source=page_crop`、`needs_review=true`、`confidence=0.5` | A31 纯矢量 PDF 与全页栅格+文字混合 PDF 均生成裁切；混合页整页图被排除 |
| 4 背景解析 | `common.py`、`04_deck_build.py`、`07_consistency_lint.py` | 解析 solid/scheme/bgRef、gradFill（stops+均值）、blipFill（图片均值+p10/p90 样本）以及 master→layout→slide 层次；04 按每页版式背景配色并按最坏样本对比度选字色；07 按逐页背景核对对比度；保存后回填 python-pptx 会丢失的模板渐变/图片背景与媒体关系（补 png content type） | A32 渐变/图片/版式覆盖三模板均 build+lint 通过，标题白字、对比度 passed；A21 深色模板回归通过 |
| 5 复杂表格 | `pptxlib.py`、`04_deck_build.py`、`06_evidence_map.py` | `headers` 支持二维多行表头；`merges` 支持 0 基矩形合并（先 merge 后填字）；`align`、`font_size`；04 迭代估算字号 8–16pt 与行高，超框记 `table_may_overflow`；06 展平表头做数字证据；`pptx_min` 兼容并退化文本 | A33 2 行表头+水平合并，`is_merge_origin/is_spanned` 通过、0 violations、表格数字证据通过；A27 回归通过 |
| 文档/测试 | `SKILL.md`、`README.md`、`METHOD.md`、`CHANGE_LOG.md`、`SUBMISSION.md`、`BENCHMARK.md`、`AGENT_BENCHMARK.md`、`README` 目录、`run_v5_tests.py` | 更新到 v5；SKILL 保持单路径精简（9,468 B / 90 行）；补表头/合并、背景、题注裁切说明 | 人工核对 |

包统计：`bohrium/v5/` 共 **26 个文本文件、377,590 bytes、最大 29,686 bytes（04_deck_build.py）**；
无二进制、无 `__pycache__`、无 token/密钥（正则扫描 0 命中）。

## 2. 真实 LibreOffice 校准（Windows LibreOffice 26.8.4.1）

| 页 | 内容 | 字号 | 行数 | 实测 line pitch | 因子 | 备注 |
|---|---|---:|---:|---:|---:|---|
| 1 | 中文长 bullet | 18pt | 4 | 21.6pt | 1.20 | 05 预测/实测跨度均 0.90in |
| 2 | 英文长 bullet | 18pt | 4 | 21.6pt | 1.20 | 与中文一致 |
| 3 | 4 个单行段落 | 18pt | 4 | 31.2pt | 1.733 | 实测段间距 9.6pt；模型 pitch 31.92pt（模型保守高 2.3%） |
| 4 | 正文 | 14pt | 3 | 16.8pt | 1.20 | — |
| 5 | 正文 | 24pt | 4 | 28.8pt | 1.20 | — |
| 6 | 标题两行 | 20pt | 2 | 24.0pt | 1.20 | 标题同样 1.20×字号 |

真实 soffice 渲染：`render_engine=soffice`、页数匹配、**0 render violations**；本机缺少 `pdffonts`，
字体替换检查被跳过并如实记入 `render_issues`（不伪造通过）。数据见
`bohrium/local-test/calibration_soffice.json` 与 `bohrium/v5/references/CALIBRATION.md`。

## 3. 测试结果（`bohrium/local-test/test_report_v5.json`）

- `python bohrium/local-test/run_v5_tests.py`：**A7–A34 共 27/27 通过**。
- v4 回归 22 项全部通过（A7…A29）；新增 5 项：
  - **A30_soffice_real**：真实 soffice 渲染，engine=soffice、页数匹配、0 violations、线跨度 0.90=0.90in；
  - **A31_caption_crop**：纯矢量 PDF 产生 `page_crop` 文件/bbox/needs_review；混合扫描 PDF 整页图被排除
    且题注裁切成功；
  - **A32_backgrounds**：渐变（stops≥2）、图片（均值+p10/p90 样本）、版式覆盖（layout_override=true）
    均正确解析，保存回填后 07 对比度 passed；
  - **A33_complex_table**：2 行表头 + 1 个水平合并，原生表格、无 violations、证据映射成功；
  - **A34_figure_placeholder**：figure 角色使用“图片与标题”版式时清理空图片占位符、图片正常放置且
    `no_empty_placeholders` 通过。
- 同时增强回归：A31 增加矢量裁切宽度覆盖检查（短题注不得裁掉宽图）；A18 预置过期 lint 报告，
  验证 09 在 06 前刷新 `consistency_report`、不会被旧输出污染。
- 说明：A22 的 fake soffice 批处理已适配 05 新增的 `-env:UserInstallation` 参数；A24 等通过。

## 4. 平台目录预检（本地 Windows + 真实 soffice）

`bohrium/gh-stage/tests/platform_preflight.py` 按平台目录结构隔离复制 Skill（仅文本文件、
无 tests/.git/pycache），写入 `skills/weekly-skill`、`input/case.json+paper+template+figures`、
`work/mainline+deck_spec`、`output`，运行 01/02/03 → `09_finalize.py`（自动发现真实 soffice）
并校验结果契约、产物、模板继承、页数与降级路径。

- 结果：**PREFLIGHT_OK，14/14 检查通过**；`status=success`、`renderer=soffice`、8 页、
  0 violations、`inheritance=true`、契约键完整、无 `__pycache__`，总耗时 14.2s（2026-12-25 补强后重跑）；
  （`bohrium/local-test/platform_preflight_report.json`）。
- 降级路径：无渲染器时 05 返回 exit 2 + `render_unavailable` 且不生成假预览；
  `FORCE_PPTX_MIN=1` 构建 exit 0、`backend=pptx_min`。
- 说明：这是 Windows 真实 soffice 的平台目录级预检，不等同于 Linux 容器预检。

## 4b. Ubuntu GitHub Actions Linux 预检

- 工作流 `.github/workflows/linux-ci.yml`（仓库提交 `350435c`）在 `ubuntu-latest` 上安装
  `libreoffice-impress`、`poppler-utils`、`fonts-noto-cjk`，运行 `compare_agents.py --selftest`、
  `make_test_assets.py` 与 `platform_preflight.py --check-fallbacks`。
- 首轮运行 **run 51739286431**：job `preflight` **succeeded，53s**，包含
  `Platform-layout preflight with real soffice` 与 artifact 上传；按预检脚本退出条件，
  成功即表示真实 Linux soffice 下 14/14 项通过（`status=success`、8 页、0 violations、
  `render_engine=soffice`、契约与降级路径通过）。唯一注解是 GitHub 的 Node.js 20 弃用提醒。
- 该结果覆盖 Ubuntu 最新 runner + apt 版 LibreOffice + Noto CJK 的平台目录预检（mock 资产）；
  v5.0.1 补丁推送后，run **51742985128**（`c41a653`）与 run **51743092585**（`75c5bc5`）均
  **completed successfully**（#4 耗时 1m24s），真实 Linux soffice 下 14/14 再次通过。
  平台正式隐藏案例与真实 base-Agent 对照仍未执行。

## 5. 本地主案例（合成 mock，经 09_finalize）

- `FINALIZE_SUCCESS`，status=**success**，slides=8/8（target=8），backend=python-pptx，
  repair=converged，lint=12/12，violations=0，evidence_issues=0，elapsed≈17.9s（含 COM 冷启动波动，
  上一次同流程为 12.6s，不作为性能结论）。
- src_checks：claims=28、with_page_locator=28、page_checked=28、numbers_checked=16、
  numbers_missing=0、weak_text_claims=0、numbers_missing_warned=0、warnings=0。

## 6. 仍未验证 / 未做的边界（诚实记录）

- **Linux 容器 LibreOffice/字体**：Windows LibreOffice 26.8.4.1 校准与平台目录预检已完成；
  Ubuntu GitHub Actions 首轮真实 Linux soffice 预检也已通过（53s，14/14）。剩余未知是平台正式
  隐藏案例、其他 Linux 发行版/字体组合与真实公版论文案例；目前 Linux 结论限于 Ubuntu latest +
  apt LibreOffice + Noto CJK + 合成 mock 资产。
- **真实 base-Agent 对照**：本地没有可调用的 base Agent API 与统一预算执行环境；仅提供协议和
  通过合成自测的 `compare_agents.py`，**未产生真实 base/skill 对照分数**；B0 朴素基线不冒充
  base Agent，不能据此宣称平台增益。
- **扫描件无文字层**：题注裁切依赖 PDF 可提取的文字题注；无 OCR 的纯扫描件不会产生裁切，只会
  保留整页预览/`full_page_images` 记录，需人工选图。
- **题注裁切启发式**：多图同页只取前两个题注；双栏/图内长标签/跨栏题注可能裁切不准，结果
  `needs_review=true`，需 Agent/人工复核。
- **背景局部对比度**：渐变/图片背景以均值和 p10/p90 样本近似；局部亮斑/暗斑可能仍存在 WCAG
  低估；python-pptx 丢失渐变/图片背景的问题由 zip 回填修复，仅覆盖模板中已有的 master/layout
  背景，不复制旧示例页的 slide 背景。
- **复杂表格溢出**：多行表头/合并单元格字号与行高仍为估算（8pt 地板）；超框会记
  `table_may_overflow`，仍依赖 05 实测与人工精简；表格仍不与图片同页（会被跳过并记 deviation）。
- **平台/GitHub**：本轮按用户要求**未提交平台**；v3 仍为最新平台提交
  （attempt 172242，71.0 partial，配额 3/5，剩余 2 次）。GitHub 仓库已同步 v5.0.0
  （main 与 tag `v5.0`）；`.github/workflows/linux-ci.yml` 已由仓库网页提交并运行成功
  （run 51739286431，53s），模板仍保留在 `ci/linux-ci.yml.template`。

## 7. Agent 从零试跑与提交前补强（2026-12-25）

为验证 Agent 只拿 `case.json` 能否独立完成，清空预写 fixture，按 `SKILL.md` 走
01→02→03→自行撰写 `mainline.json`/`deck_spec.json`→09（真实 Windows LibreOffice）：

- **mock 案例**（8 页）：`status=success`、8/8、lint 12/12、render violations=0、
  evidence issues=0；claims=24 全部有页定位、numbers_checked=12/missing=0；耗时 15.8s。
  自写 spec 覆盖多行表头+合并单元格原生表格、pypdf 图、双栏图+要点；人工检查逐页 contact sheet
  无溢出/截断。结果见 `dryrun_mock/output/result.json`。
- **矢量+渐变案例**（5 页，新建 2 页纯矢量 PDF + 渐变背景模板）：`status=success`、5/5、
  lint 12/12、violations=0、evidence issues=0；claims=12、numbers_checked=6/missing=0；
  耗时 10.5s；背景识别 `source=master_gradient`、stops `0B1F3A/123B6B`；2 张图均为
  `page_crop`（`needs_review=true`）；人工检查渐变/白字与裁切图完整。结果见
  `dryrun_vector/output/result.json`，汇总见 `local-test/dryrun_summary_v5.json`。
- **试跑发现并修复的 3 个缺陷**：
  1. `02_pdf_inventory.py`：短题注按题注宽度裁切会截断宽矢量图（原 bbox x 102–353，修复后
     30.6–581.4）。改为词级双栏判定、合并基线按空隙拆分题注组；单栏默认全宽，双栏才限定题注列，
     并用重叠而非中心判定正文行。手工双栏矢量检查裁切 x 18–215（仅左栏），A31 增宽高覆盖断言。
  2. `04_deck_build.py`：figure 角色落在“图片与标题”版式时标记使用占位符却插入普通图片，
     留下空图片占位符导致 `no_empty_placeholders` 失败。改为移除空占位符并记录
     `replaced_with_picture_shape`；新增 A34。
  3. `09_finalize.py`：同一输出目录重跑时，06 会读到上一次残留的 `consistency_report`，
     把已修复的 lint 失败带入 evidence map。改为 lint 后、06 前先刷新 OUTDIR 报告；A18
     预置过期报告做回归。
- 修复后重跑：v5 套件 **27/27**、mock/矢量试跑均 success、平台目录预检 **14/14（14.2s）**。

## 8. 结论

v5 按顺序补齐了上一轮列出的五项本地边界：真实 soffice 校准证明行高模型 1.20×字号与预测跨度
在 Windows LO 26.8 上成立；矢量/扫描题注裁切、渐变/图片/版式背景、多行表头/合并表格均有
可复现的自动化测试与诚实降级；base-Agent 对照交付了可执行工具与预注册规则，但没有伪造真实
对照结果。提交前 Agent 从零试跑进一步修复了宽图裁切、空图片占位符与过期 lint 报告三个缺陷；
修复后 v5 本地 **27/27**、两个从零试跑 success、Windows 平台目录预检 **14/14**，Ubuntu CI
  run 51742985128 / 51743092585 在真实 Linux soffice 下再次通过（14/14，1m24s）。Linux 预检基于
  合成资产，真实公版/隐藏案例与真实 base-Agent 对照仍待验证，是否使用剩余平台配额应结合后续
  真实案例结果决定。
