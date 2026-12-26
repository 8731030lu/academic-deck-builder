# CHANGE_LOG.md — 版本记录

## v6.0.0（2026-12-26，候选；已合并 GitHub main 并通过 Ubuntu CI，未提交平台）

v5.0.1 平台 attempt 181180 得分 69.3333（partial，harbor_errors=0），低于 v2 72.0 / v3 71.0；
复盘认为 v5 的复杂化功能与精简 SKILL 遗漏旧 deck 主路径稀释了收益。v6 不继续叠加高风险功能，
回到 **v4 脚本（v3 安全机制的本地精炼版）+ 恢复旧 deck 适配主路径 + spec 预校验**：

- **旧 deck 适配恢复为主路径**：`SKILL.md` Step 0 读取 `case.json`，识别 `existing_deck`/
  `existingDeck`/`start_deck` 等字段；Step 2 强制 `04b_deck_adapt.py <existing.pptx> /app/work`，
  保留 `meta.adapted=true`、`meta.source_existing_deck`、每页 `adapted_from` 与 `adapt_map.json`；
  04b 同时写出 `deck_spec.adapted.json` 骨架副本，并统一使用绝对工作目录/图片路径。
- **新增 `spec_preflight.py`**：09 前校验 slide 数等于 case 目标、role 合法、标题/内容页 `title_src`、
  bullet `src`（closing 豁免）、`note`、图片文件/ref/caption/src、table 结构（禁止与图同页）、
  existing deck 是否经过 04b 适配（`meta.adapted` + `adapt_map.json`）；真实论文/旧 deck/普通
  页面路径按 `workdir`/spec/case 目录/当前目录解析相对路径；输出 `SPEC_PREFLIGHT_OK/FAIL`
  与 `spec_preflight_report.json`，错误必须清零才能进入 09。
- **修复从 v5 回移**：04 图片占位符页不再留下空占位符（`picture_ph_used=false`，图片用普通
  图片 shape 放入占位符区域）；09 在 06 前刷新 `OUTDIR/consistency_report.json`，避免同目录重跑
  读到旧 lint 报告；09 复制 `adapt_map.json`/`deck_spec.adapted.json`/`spec_preflight_report.json`，
  并在 `result.json` 记录 `main_result.adapted` 与 `adapt_map`。
- **图页版式选择**：04 的 figure 角色优先 `Title Only`/`仅标题`（无则回退 Picture with Caption），
  使图页标题在顶部、图区更大；真实论文验证中两图页由上下堆叠改为并排。
- **验证**：v6 本地套件 A7–A32 **25/25 通过**（v4 22 项全回归 + A30 preflight 正/反例 +
  A31 旧 deck `04b→preflight→09` 成功 + A32 真实论文/模板 9 页成功）。真实材料手工验证：
  `Attention Is All You Need`（15 页 PDF）+ 真实模板，09 `FINALIZE_SUCCESS`（9/9 页、lint 12/12、
  0 violations、0 evidence issues、27 claims 页级核对、19 个数字核对、0 missing）；旧 deck 适配
  3 页案例 `FINALIZE_SUCCESS`（`adapted=true`）。真实渲染使用 LibreOffice 26.8。
- **干净环境冷启动**：`bohrium/local-test/run_v6_cleanroom.py` 将 v6 复制到隔离的
  `skills/weekly-skill`，只用新 `input/work/output`、无预生成报告，经真实 soffice 跑通
  真实论文 9 页（27 claims/19 numbers/0 missing）与旧 deck 3 页（未填骨架 preflight 返回 1；
  `adapted=true`）；并在同一输出目录写入伪造旧 lint 报告后重跑 09，确认报告刷新且仍 success。
- **Linux CI 与 GitHub**：v6 已合并到 GitHub `main`（并保留 `v6-candidate` 分支）并通过 GitHub Actions
  `linux-preflight`（run `51952771665`，job `160628158309`，Ubuntu + 真实 soffice）：既有
  platform_preflight 与新增 v6 clean-room（普通 + 旧 deck）检查均通过；artifact
  `linux-preflight-report` 已生成。
- **未做**：未提交平台（配额 remaining=1，保留）；v3 平台评分快照未改动；
  真实基础 Agent 对照、容器内字体行高校准仍待平台验证。

## v4.0.0（2026-12-21，本地聚焦改进；未提交平台、未推送 GitHub）

基于 v3 平台 71.0（partial，attempt 172242）低于 v2 72.0 的复盘，v4 不加新框架，只做减负与误伤修复：

- **SKILL 入口瘦身**：`SKILL.md` 25.2 KB / 341 行 → **8.9 KB / 137 行**；默认只保留一条路径
  （盘点 → 写 mainline/deck_spec → `09_finalize.py` → 按 result 修 spec 重跑），分步调试/旧流程移到
  `references/STEPWISE.md` 按需阅读；硬规则、异常速查、交付自查保留。目标：降低 Agent 指令负担与
  请求数，减少“读 25KB 再试错”的风险。
- **版式安全系数**：`layout_planner.py` 新增 `FIT_RATIO=0.92`（标题/正文适配由 98%/100% 改为 92%），
  为 LibreOffice/字体替换可能带来的 3–5% 行高差留余量；本地 PowerPoint 仍通过全部测试。
- **最大页数下先紧凑再放弃**：`08_repair_loop.py` 在 `slide_count` 硬上限处新增 `R2-COMPACT`：
  正常地板 14/12/12pt 仍溢出且不能再拆页时，先允许该页按紧凑地板 11/10/10pt 重排（04 对应
  `compact` 分支，`build_log.fit.compact=true`），仍溢出才 `R-UNRESOLVED`；不丢内容、不越页数。
- **证据检查分层（减少假阴性）**：
  - `06` 支持页码变体 `pp.3-4`、`p.1, p.4`、`第3-4页`、`p.3–4` 等（逗号/范围列表）；
  - 页面文本不完整/过短（`page_reliable=false`，旧 preview 或扫描页）时，页级数字缺失从 issue
    降为 **warning**（写入 `checks.warnings` 与 `src_checks.numbers_missing_warned`）；
  - claim 文本覆盖率低（weak_text）改为 warning，不再单独把 status 压成 partial；
  - `09_finalize` result.json 新增 `evidence_warnings` 与 `evidence_warning_details`（不阻断 success）。
- **原生可编辑表格（v4）**：`deck_spec` 新增 `table: {headers, rows, src, col_widths}`；`04` 用
  python-pptx 生成原生表格（表头用模板 `accent1`，正文用主题背景/文字色，按行数/高度自动 8–13pt），
  表格占用内容区，可与 bullet 共存；`pptx_min` 退化为文本并记 `table_simplified_to_text`；
  `06` 将表格单元格作为 claim 做全文数字核对与页级数字核对（`slides[].table` 记录），
  `SKILL.md` 给出示例并建议表格页不配图。
- **旧 deck 适配**：`04b_deck_adapt.py` 现在保留 title/subtitle 占位符文本，并把同一页多张图片写入
  `figures[]`（单图仍用 `figure`），避免旧 deck 多图只取第一张。
- **测试**：v4 套件 A7–A29 共 **22/22 通过**（v3 19 项全回归 + A27 原生表格/表格数字证据 +
  A28 页码范围与不可靠页 warning 降级 + A29 旧 deck subtitle/多图适配）。本地主案例 09 仍
  `FINALIZE_SUCCESS`（8/8 页、lint 12/12、0 violations、0 evidence issues）。
- 仍未做/未验证：真实 LibreOffice 行高校准（本机无 LibreOffice）、矢量/扫描图回退、
  真实基础 Agent 对照实验；这些留待平台/真实案例验证，不以本地 mock 代替。

## v3.0.0（P0 补强 + P1 图抽取回退/字体探针 + P2 仓库生态；已提交 attempt 172242）

新增脚本：
- `09_finalize.py`：一键收尾编排器。参数 `<case.json> <deck_spec.json> <template.pptx> <OUTDIR> <WORKDIR>
  [--max-rounds 2] [--no-repair] [--no-previews]`。依次运行 layout_metrics → layout_planner →
  08_repair_loop（04+05 有界循环）→ 05 终检（复用 PDF 生成预览）→ 07 lint → 06 证据映射；
  把 mainline/build_log/repair_log/consistency_report/pdf_report/metrics_report/layout_plan/env_report/
  template_report 以及最终 deck_spec 复制到 OUTDIR；生成 `result.json`：顶层保留 case.json
  `output_contract` 全部字段（`slide_count` 用实测页数）、`case_id`、status（success/partial/failed）、
  inputs/outputs/main_result/uncertainty/change_log；把 case.json 的 `slide_count` 作为 08 的
  `--max-slides` 硬上限；校验页数/继承/渲染/lint/证据问题；写 `finalize_stages.json`（每阶段耗时与退出码）。
  按 stage 失败/未收敛给出 partial/failed 与 uncertainty 原因。
- `common.py` 新增 `hex_to_rgb/rgb_to_hex/rel_luminance/contrast_ratio/read_theme_and_bg`：
  从 pptx 包解析主题 clrScheme 与母版 `<p:bg>`（solidFill/schemeClr/bgRef），供 04/07 共用。

修改脚本：
- `04_deck_build.py`：颜色不再硬写 `1F1F1F/595959/404040`。按模板母版背景亮度选择主题 `dk1`
  （浅底）或 `lt1`（深底），必要时按 WCAG 对比度 <4.5 回退到纯黑/纯白；记录
  `build_log.colors`（dk1/title/body/subtitle/footer/caption/accent/background）与
  `build_log.background`（hex/source/dark_follow_lt1）；`accent1` 保留供下游使用；副标题/图注/
  缺图占位文字统一走 COLORS。
- `05_render_check.py`：新增 `--no-previews`（跳过 pdftoppm，供修复循环中间轮节省时间；不再因
  “未生成预览”记 issue）；最终轮仍用 `--pdf` + 默认预览刷新；渲染钩子/soffice 行为不变。
- `06_evidence_map.py`：
  - 支持多图 `figures[]`：每页 evidence 写入完整 `figures` 列表（`figure` 保留首图兼容），
    逐张检查“放置的图必须在标题/图注/bullet 中被引用”，`coverage.figure_refs` 基于 figures[]；
  - 新增 **C2 页级定位校验**：从 claim 的 `src` 解析 `p.3`/`pp.2-4`/`page 3`/`第3页`，用
    `pdf_report.pages[].text` 的对应页文本核对：claim 中的数字必须出现在所引页（而不是全文
    任意位置）；中文页（≥20 CJK 字）额外计算 CJK bigram + 英文词的覆盖率，<0.12 且单元数≥6
    判为 `claim text largely absent from cited page`；新增 `src_checks` 汇总
    （claims/with_page_locator/page_checked/numbers_checked/numbers_missing/weak_text_claims）与
    coverage.page_level_sources；`slide.src_checks` 逐条记录 pages/numbers/coverage/supported；
  - `deck` 块补充 colors/background。
- `07_consistency_lint.py`：对比度改为按 deck 实际背景计算（`read_theme_and_bg` 解析母版背景；
  build_log 有 background 时兜底），`contrast.details` 记录 `background` 与 `background_source`；
  深色模板使用 lt1 浅色字时不再误报；描述更新为 “vs deck background”。
- `08_repair_loop.py`：修复状态机加约束与分流：
  - 只有 `body_box_overflow/text_out_of_page/text_in_margin`（以及 build_log.fit.overflow）触发
    R1/R3；`text_missing/empty_page/image_out_of_page` 等非版式违规不缩字不拆页，直接
    `unresolved` 并记录类型；
  - violation 的物理页号按 spec 顺序映射到 slide id（避免 id 非顺序时错配）；
  - `--max-slides N`（或 case.json `slide_count` / `CASE_MAX_SLIDES` / WORKDIR/case.json）：拆页会
    导致 len+1 > N 时禁止 R3，记 `R-UNRESOLVED reason=max_slides_reached`；若无任何可改变 spec
    的动作立即停止为 unresolved（不再空转重渲染）；
  - 04 构建失败时记录 `build_failed` 并停止，不再对 stale deck 运行 05；
  - 中间轮 05 带 `--no-previews`，结束时用 `--pdf` 复用最后一次 PDF 刷新报告与预览一次。
- `02_pdf_inventory.py`：每页新增完整单页文本 `text`（≤20000 字符）供 06 页级校验；保留
  `text_preview` 兼容旧报告。**无 PyMuPDF 图抽取回退**：用 pypdf 解析页面内容流
  （ContentStream 的 q/Q/cm 矩阵 + `/Name Do`）计算图片放置 bbox（PDF pt，top-left 约定），
  按 SHA-1 去重保存到 `WORKDIR/figures/` 并写入 `figures[]`（`source=pypdf`、
  `bbox_source=pypdf_content_stream`、`file`、`px`、`size_pt`）；`figure_extraction` 记录
  `pymupdf` / `pypdf_fallback` / `none`。本地无 fitz 时 mock 论文 6 页可检出 p.3/p.4 两张图
  （bbox 342.8×218.9pt）并保存 2 个 PNG。
- `layout_metrics.py`：新增 `_font_cjk_capable()` 字族探针——先查文件名/族名提示，再用
  Pillow 载入字体测 U+4E2D 字宽（CJK≈1.0em；Arial 0.75em/Calibri 0.5em notdef 会被拒），
  缓存结果；修正 fc-match 对缺失 CJK 候选返回拉丁字体时被误当 CJK 的问题（候选必须实测
  可画 CJK）；`resolve_family` 对 ea/latin 候选与 fallback-any 都用能力判定。
- `pptxlib.py`：`ensure_pptx()` 的 pip 安装改为快速失败（`--timeout 10 --retries 0`，整体默认
  ≤35s，可用 `PPTX_PIP_TIMEOUT` 覆盖，`PPTX_NO_PIP=1` 跳过），避免无网容器耗 240s 才降级。
- 仓库生态（GitHub 仓库同步）：`LICENSE`（MIT）、`requirements.txt`、`tests/`
  （`make_test_assets.py` 合成素材生成、`run_tests.py` A7–A26 自举回归、`benchmark.py`
  B0 vs Skill 本地对照、PowerPoint COM 渲染夹具 `hook_render_pdf.py`/`render_pdf_com.ps1`、
  `fixtures/`、`tests/README.md`）。
- 文档同步：SKILL.md（v3 流程：推荐 09 一键收尾 + 6b–8 分步调试；硬规则增加 slide_count 上限、
  模板背景色、违规类型分流、页级证据）、README/METHOD/SUBMISSION/EXAMPLE/BENCHMARK 更新版本与说明。

本地验证（v3，非官方）：
- 主案例（8 页 mock，经 09_finalize 一键收尾）：`status=success`，slides=8/8 target，lint 12/12，
  violations=0，repair converged，evidence issues=0，`src_checks`：28 claims 全部有页码定位、
  28 条完成页级核对、numbers_missing=0，elapsed≈15.7s；result.json 顶层含 report_url/slide_count=8。
- 回归 + 新特性测试 A7–A26 共 19/19 通过：A7–A16 保持通过（长标题、cover、多图 grid、字体回退、
  低对比度、无渲染器、数字错配、修复收敛、度量精度）；A17 页级错引（92.7 引到 p.2）被 C2 捕获；
  A18 finalize 契约/产物/stages；A19 max-slides=1 禁止拆页并记 max_slides_reached；
  A20 figures[] 多图证据映射；A21 深色模板 (#0B1F3A) 文字自动转 lt1 且 contrast 按深底通过；
  A22 伪造 soffice.cmd 走通 05 的 soffice 分支（render_engine=soffice、有预览）；
  A23 FORCE_PPTX_MIN 兜底构建（backend=pptx_min、inheritance=false）；
  A24 `--pdf --no-previews` 跳过预览且 status=rendered；
  A25 无 fitz 时 pypdf 图抽取回退（p.3/p.4 图、bbox、保存文件）；
  A26 改名 CJK 字体（无文件名提示）被字宽探针识别、拉丁字体被拒。
- 未实测边界保持诚实记录：真实 LibreOffice 渲染行距（本地伪造 soffice 验证调用链但仍是 COM 渲染）、
  真实 Linux 容器缺少 CJK 字体/无 PyMuPDF 时的图抽取（本机无 fitz 已验证 pypdf 回退；容器字体
  探针为逻辑测试）、平台 3 个固定案例。

## v2.0.0（度量版式 + 渲染实测闭环；平台评分 72.0/100，outcome=partial）

新增脚本：
- `layout_metrics.py`：字体文件索引（Windows/Linux/macOS 字体目录）+ 可选 fc-match；Pillow/FreeType
  实测字符 advance width；CJK/拉丁分字体测量；粗体字重匹配；换行（CJK 按字、拉丁按词）；
  标题高度与正文块高预测；字体回退/替换记录；无字体时降级 heuristic。
- `layout_planner.py`：规则化版式计划（R-TITLE-OK/SHRINK/OVERFLOW、R-BODY-OK/SHRINK/OVERFLOW、
  R-FIG-CONTAIN/COVER/GRID）；标题 28→24→20pt 阶梯（≤3 行）；正文 −2pt/步至地板 [14,12,12]；
  多图 1×2 / 2×2 网格与图注条。
- `07_consistency_lint.py`：12 项全册一致性检查（继承链、页数一致、标题位置、页脚/页码存在与
  位置、字号地板、run latin+ea、空占位符、图片比例、WCAG 对比度、notes），输出
  `consistency_report.json`；title/closing 页豁免页脚/页码/notes。
- `08_repair_loop.py`：读 `render_report.violations` + `fit.overflow`，R1 缩字→R3 拆页状态机，
  最多 2 轮修复（共 3 次构建+渲染）；渲染不可用即停止不伪造；输出 `repair_log.json` 与
  `deck_spec.repaired.json`。

修改脚本：
- `pptxlib.py`：`add_picture` 实现 cover 真裁切（图片框=容器矩形，按宽高比差设置
  `crop_left/right/top/bottom`，`aspect_ratio_error=0`，返回 crop 数值）；contain 返回
  `aspect_ratio_error`；`ph_kind` 先判定 SUBTITLE 再判定 TITLE（修 v1 封面空 Subtitle 占位符残留）；
  `normalize_zip` 将 OOXML 包的 zip 条目时间戳归一化（同输入同路径重复构建字节一致，幂等）；
  pptx_min 的 cover 退化为 contain 并标 `cover_unsupported`。
- `04_deck_build.py`：接入 `layout_metrics` + `layout_planner`；标题按真实占位符框做阶梯适配，
  写入 `title_fit`；正文按真实度量缩字/判溢出，写入 `fit`（含 `box_xywh_in`、`est_h_in`、
  `overflow`、`sizes`、`paragraphs`）；读取 `env_report.json` 做字体回退（缺失、无 CJK 覆盖、
  latin 回退）并写 `font_substitutions`；支持 `figures[]` 多图 grid、单图 cover/contain、
  `fit=cover` 真裁切；去除空占位符保持 lint 通过；`build_log.json` 升级 schema 2.0
  （`decisions` 规则号、`fonts`、`font_substitutions`、`title_fit`、`fit`、`figures[]`）。
- `05_render_check.py`：新增 `--pdf` 复用已渲染 PDF、`RENDER_HOOK` 本地渲染钩子；
  `pdftotext -bbox` 文本 bbox 解析（纵向用 bbox 中心规避 CJK FontBBox 膨胀，横向用实际 advance）；
  `violations[]`：`text_out_of_page`/`text_in_margin`/`text_missing`（token 覆盖率<0.98）/
  `empty_page`/`image_out_of_page`（fitz）/`body_box_overflow`（墨迹底 vs 版心框底）；
  逐页 `token_coverage`、`measured_body_line_span_in` vs `predicted_body_span_in`、`notes_len`；
  pdffonts 可用时记录 `fonts_used`/`font_substitutions`；schema 2.0。
- `06_evidence_map.py`：并入 `consistency_report` 摘要与 `render_report.violations`；图号双向引用
  （放置的图必须在标题/图注/bullet 中被引用）；`render_violations`、`font_substitutions` 字段；
  `export_render` 要求渲染成功且 0 violations；schema 2.0。
- `01_env_probe.py`：增加 `fc-match` 探测。
- `common.py`：`run()` 改为字节捕获 + UTF-8 replace 解码（避免 Windows GBK 控制台破坏
  pdftotext/soffice 输出）。
- 文档：`SKILL.md`、`METHOD.md`、`SUBMISSION.md`、`EXAMPLE.md`、`README.md` 全面同步 v2 流程、
  规则号、schema 与阈值；新增 `BENCHMARK.md`（B0/B1/B2 本地合成对照）。

校准与验证（本地合成案例 + 对抗用例，非官方）：
- 行高模型经 PowerPoint COM 渲染 + PNG 行剖面校准：PowerPoint 行距 = 1.20×字号（18pt→21.6pt），
  段间距 = 母版 `spcBef` 20% 行高 + 构建写入 6pt 段后距（18pt 单行 bullet 段 pitch=31.9pt）；
  改正了初版基于字体 ascent/descent 的 1.44em 模型（长段落多行换行误差 18–20%）。
- 主案例（8 页 mock）：渲染 8/8、violations=0、token 覆盖率 1.0、lint 12/12、evidence issues=0、
  正文行跨度预测-实测页均误差 0.1%。
- 对抗用例 A7–A16（`test_report.json` 9/9）：长标题缩到 24pt/3 行；cover 裁切 0.1876/侧、
  比例误差 0；2 图/4 图 grid；缺字体回退并记录；低对比度 #FFF2A8 被 lint 捕获；无渲染器诚实
  降级；数字 99.9 被 06 捕获；3 条超长 bullet 两轮拆页收敛为 3 页；中/英/多要点三页误差 0.00–0.08%。
- 基准对照（本地合成、非官方）：B0 朴素 6/12 lint、2 图失真、标题溢出 1 页、cov_min 0.569；
  B1（v1）11/12 lint、四图丢失、标题溢出 1 页、overflow 日志 1 页未修复；B2（v2）12/12 lint、
  0 失真、标题溢出 0、cov_min 1.0、2 轮修复收敛 9 页。

## v0.1.0（初始版，平台已评分 69.67/100，outcome=partial）

- 范围：论文/研究材料 → 指定模板学术 PPT；支持旧 deck 适配（04b）。
- 流程脚本：01 环境探测 / 02 PDF 盘点 / 03 模板盘点 / 04 构建 / 04b 旧 deck 提取 /
  05 渲染复核 / 06 证据映射。
- 后端：python-pptx 主路径（真实母版/版式/占位符继承）；pip 安装失败时 pptx_min 标准库兜底
  （无模板继承、无备注，如实记录）。
- 规则：字号阶梯与地板、等比图片适配（contain/cover）、中英文字体双 run、主题色、溢出拆页、
  逐页证据映射、渲染页数与字体替换复核。
- 维护：修改规则需同步 METHOD.md 与本文件；不引入二进制资源；文本资源 <2MB。
