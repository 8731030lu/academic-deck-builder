# METHOD.md — 方法与规则细则 v2.0（供复核、复用与维护）

本文件说明 academic-deck-builder v2 的方法、公式、规则号与阈值；全部规则同时内置于 `scripts/`
各脚本，SKILL.md 只保留执行摘要。文档与脚本同版本维护，修改需同步更新 CHANGE_LOG.md。

## 0. 输入契约（deck_spec.json，04/04b 的输入）

```json
{"meta": {
   "audience": "", "duration_min": null, "slide_count_target": null,
   "author": "", "date": "", "slide_size_in": [13.333, 7.5],
   "font_title_latin": null, "font_title_ea": null, "font_latin": null, "font_ea": null,
   "title_size": 28, "body_sizes": [18, 16, 14], "footer_on": true, "page_num_on": true,
   "adapted": false, "source_existing_deck": null},
 "slides": [
   {"id": 1, "role": "title|agenda|section|content|two_col|figure|closing|blank",
    "layout": null,            // 精确版式名；null=按映射表自动选择
    "title": "", "title_src": "",
    "subtitle": "",            // 仅 title 角色
    "bullets": [{"text": "", "level": 0, "src": "p.3 §2.2", "bold": false}],
    "figure": {"file": "/abs/path.png", "ref": "Fig. 1", "caption": "", "src": "p.4",
               "fit": "contain|cover", "side": "right|left|bottom|full"},
    "figures": [ /* v2: 多图列表，元素同 figure；与 figure 二选一 */ ],
    "body_sizes": [18, 16, 14], // 可选：覆盖该页起始字号（修复循环 R1 写入）
    "note": "讲稿要点（30–60 词）", "footer": "来源: ..."}]}
```

`role` 必填；`bullets[].src` 必填（title 页除外）；`figure.file` 不存在时 04 自动降级为缺图占位框；
`figures` 非空时按多图 grid 处理，`figure` 字段被忽略。

## 1. 模板套用（母版/版式/占位符）

- `03_template_inspect.py` 用 python-pptx 枚举模板 `slide_layouts` 与占位符（idx/类型/位置/提示文本），
  读取主题字体（major/minor 的 latin+ea）与配色（dk1/accent1-6），产出 `template_report.json`。
- `04_deck_build.py` 通过 `prs.slides.add_slide(layout)` 添加页面 → slide→layout→master 关系真实存在
  于 OOXML（slide rels → slideLayout，layout rels → slideMaster）；build_log 逐页记录版式名与 master。
- 占位符按 kind 映射（subtitle 先于 title 判定，避免 `SUBTITLE` 被 `TITLE` 子串误伤）；未使用占位符
  被删除，页脚/页码优先写模板 footer/slide_number 占位符（缺失时左下有 `SourceFooter` 文本框、
  右下有 `PageNum` 文本框）。
- 兜底路径：python-pptx 完全不可用时 `pptx_min` 用标准库写最小合法 OOXML（含 master/layout/theme，
  继承关系存在但不是组织方模板；inheritance=false、deviations 记 `template_unavailable`；无备注）。

## 2. 真实字体度量（layout_metrics.py）

**字体定位**：扫描系统字体目录（Windows Fonts、`/usr/share/fonts`、`~/.fonts`、matplotlib ttf 等）
建立文件名索引；`fc-match`/`fc-list` 可用时优先（Linux）；显式别名表覆盖 `Microsoft YaHei→msyh.ttc`、
`DengXian→Deng.ttf` 等。请求字体按「精确文件名 → 常见别名 → 去空格名 → 子串」匹配；仍缺失时按
偏好链回退：ea 为 Noto Sans CJK SC → Noto Sans SC → Microsoft YaHei → SimHei → DengXian →
WenQuanYi Zen Hei → Source Han Sans SC → SimSun；latin 为 Calibri → Carlito → Arial →
Liberation Sans → DejaVu Sans → Noto Sans。CJK 字体判定用文件名/家族提示词（`CJK_HINTS`），
请求的 ea 字体若无 CJK 覆盖则替换为回退 CJK 字体。每次替换写入 `MetricsEngine.substitutions`。

**字符宽度**：`PIL.ImageFont.truetype(path, round(size)).getlength(ch)`（FreeType 实际 advance，
单位 pt）。CJK 字符用 ea（CJK）字体测量，其余字符用 latin 字体。粗体优先找同族 `*bd/*b/*bold`
文件，找不到时对宽度乘 1.03 并在 `_load_font` 标记 synth。完全无字体文件时退化为经验 em 宽度并
标记 heuristic（记录在 metrics_report.engine）。

**换行**：贪心算法；CJK 按字断行，拉丁按词（空格）断行，词内不拆；空格在行首不计宽。
每段可用宽度 `W = (box_w_in − 2×INSET_X − marl) × 72`，`INSET_X=0.10in/侧`，
`marl = [0.375, 0.50, 0.75]in`（母版 bullet 缩进）。

**行高与块高（v2 实证模型，PowerPoint COM 渲染 + PNG 行剖面校准）**：
- 行距 `line_h = 1.20 × size`（18pt → 21.6pt，中英同值）；
- 段前距（母版 bodyStyle `spcBef spcPct=20000`）= `0.20 × line_h`；
- 段后距（构建脚本写入 `space_after=Pt(6)`）= 6pt；
- 文本块高 `H = Σ_i lines_i × line_h_i + Σ_{i>1}(0.20 × line_h_i + 6pt)`（不含末段后距与内边距，
  与 PDF 首行顶→末行底的行顶跨度一致）。
- 标题高 `H_title = lines × 1.20 × size`，占位符框宽 `box_w_in − 2×INSET_X`。

**为什么不用字体 ascent/descent**：本地实测 Noto Sans SC 的 hhea 行高为 1.22em、微软雅黑 1.39em，
但渲染行距恒为 1.20×size；v2 最初用字体度量算出 1.44em 版本，长段落多行换行误差达 18–20%，
改用 1.20 模型 + 20% 段前距后，主案例与 A16 误差 0.0–0.1%（见第 7 节）。

## 3. 版式规划（layout_planner.py）与规则号

| 规则 | 触发 | 行为 |
|-|-|-|
| R-TITLE-OK | 首选字号（默认 28pt）下 `lines≤3` 且 `H_title≤box_h` | 保持 |
| R-TITLE-SHRINK | 首选放不下，沿 28→24→20 阶梯降档后满足 | 记录新字号/行数/高 |
| R-TITLE-OVERFLOW | 20pt 仍放不下 | `fits=false`，04 记 deviation `title_overflow_unresolved` |
| R-BODY-OK | 起始字号 [18,16,14] 下 `H ≤ 0.98×box_h` | 保持 |
| R-BODY-SHRINK | 超过 98% 盒高，整页各层 −2pt/步（不低于 [14,12,12]）后满足 | 记录 `shrunk_from` |
| R-BODY-OVERFLOW | 触地板仍 `H > 0.98×box_h` | `overflow=true`，交修复循环 R3 拆页 |
| R-FIG-CONTAIN | 单图 `fit=contain` | 等比缩放居中 |
| R-FIG-COVER | 单图 `fit=cover` | 真实裁切（见 §4） |
| R-FIG-GRID | `figures` 数量 ≥2 | 2 图按区域宽高比选 2×1 或 1×2；3–4 图 2×2；间距 0.15in，图注条 0.30–0.32in |

`layout_planner.py` 的 CLI 用名义盒子给出快速计划（`layout_plan.json`）；04 在真实占位符几何上
（title/body 占位符实际 left/top/width/height，图文并排时 body 收窄到 `0.52×slide_w − 0.75`）
重新调用同一 `plan_title/plan_body` 函数，结果写入 build_log（`title_fit`/`fit`）。

## 4. 图表适配（04 + pptxlib）

- **contain**：`scale = min(cw/iw, ch/ih)`，显示尺寸 `iw×scale, ih×scale`，在容器内居中；
  返回 `aspect_ratio_error = |disp_ar/src_ar − 1|`（≈0）。
- **cover（真裁切）**：图片框直接设为容器矩形 `(x,y,cw,ch)`；裁切量按宽高比差取一半：
  `if src_ar > dst_ar: crop_left = crop_right = (1 − dst_ar/src_ar)/2`；否则
  `crop_top = crop_bottom = (1 − src_ar/dst_ar)/2`；显示比例严格等于容器比例
  （`aspect_ratio_error = 0.0`），返回 `crop` 数值写入 build_log。
- **多图 grid**：`grid_cells(box, n)` 扣除间距（0.15in）与每格图注条（0.30in）后均分；每格
  放一张图（contain/cover 均可），图注 11pt 置于格底；`figures[i].cell` 与 `placed` 写入 build_log。
- **短边提醒**：lint 对显示短边 <2.0in 的图片给 warning（不判失败；4 图 2×2 在 4.5in 高
  picture 占位符中每格约 1.85in，属正常网格尺寸）。
- 缺图/坏图：灰色占位框 `[图缺失: Fig.X - 来源]`，evidence_map 标 missing，不替换、不伪造。
- 图号：正文引用的 `Fig. N/图 N` 必须存在于 mainline.figures（06 B 检查）；已放置的图必须在
  标题/图注/bullet 中至少被引用一次（06 双向检查）。

## 5. 渲染实测（05_render_check.py）

- 渲染器优先级：`--pdf <path>`（复用已有 PDF）→ `soffice --headless --convert-to pdf` →
  环境变量 `RENDER_HOOK`（本地测试钩子，非容器路径）。两者都不可用 → `status=render_unavailable`，
  退出码 2，**不生成假预览**。
- 预览：`pdftoppm -png -r 110` → `pages/page-*.png`；页数：pypdf 读 PDF 页数 vs pptx 页数。
- 文本 bbox：`pdftotext -bbox -enc UTF-8` 解析 XHTML `<page width height><word xMin yMin xMax yMax>`。
  **说明**：pdftotext 对 CJK 的 word 纵向 bbox 使用字体 FontBBox（比墨迹高约 0.9em，偏低/偏高），
  横向 xMin/xMax 为 advance 宽度精确；因此纵向边界用 bbox 中心（≈墨迹中心），横向直接用 x0/x1。
- 违规类型（`violations[]`）：
  - `text_out_of_page`：横向出页面或 bbox 中心出页面（左右/上下边距 0 判定）；
  - `text_in_margin`：横向越过页面边距 0.08in 或中心越过上下边距 0.05/0.04in；
  - `text_missing`：逐页 token 覆盖率 <0.98（token = 长度≥2 的拉丁/数字词 + CJK 二元组）；
  - `empty_page`：无文字且（fitz 可用时）无图片矩形；
  - `image_out_of_page`：PyMuPDF 可用时图片矩形越出页面 >0.5pt；
  - `body_box_overflow`：由 build_log `fit.box_xywh_in` 与末段字号估计墨迹底（行中心 + 0.44×字号）
    > 占位符底 + 0.10in；页脚词按 build_log.footer 文本与页码识别剔除。
- 逐页记录：`token_coverage`、`unmatched`（前 12 个）、`measured_body_line_span_in`（正文行顶
  跨度：剔除 bullet 符号后的同类行聚类，容差 16pt 合并中英文字体顶差）、
  `predicted_body_span_in`（build_log 预测块高 − 末段行高）、`body_box_bottom_in`、
  `measured_body_bottom_in`、`notes_len`。
- 备注：pptx 回读 notes 长度（PDF 不含备注属正常行为，不作缺陷）。
- 字体：`pdffonts` 可用时比对 `fonts_requested`，缺字体列入 `font_substitutions`；不可用则在
  `issues` 如实记录 "pdffonts missing"。

## 6. 自动修复循环（08_repair_loop.py）与一致性 lint（07）

### 6.1 修复状态机

每轮：写 `deck_spec_roundN.json` → 04 构建 → 05 渲染实测 → 读 `violations` + `fit.overflow`。
- 无违规且无 overflow → `converged`。
- 渲染不可用 → 停止，`status=render_unavailable`（不伪造收敛）。
- 对有违规/溢出的页：
  - **R1-SHRINK**：`fit.sizes` 中任一层 > 地板（[14,12,12]）→ 整页各层 −2pt，写 `body_sizes`；
  - **R3-SPLIT**：已触地板且 `len(bullets)>1` → 按中点 `k=(n+1)//2` 拆两页，保序；次页标题加
    「（续）」（已有后缀不重复）；`figure/figures/layout` 只留前页；全部 slide id 重排 1..N；
  - **R-UNRESOLVED**：单 bullet 仍溢出 → 记录，不静默通过。
- 最多 `--max-rounds 2` 轮修复（共 3 次构建+渲染）；输出 `repair_log.json`（每轮 violations、
  actions before/after、converged）与 `deck_spec.repaired.json`；`status` ∈
  {converged, unresolved, render_unavailable}。

### 6.2 一致性 lint（12 项，`consistency_report.json`）

| # | id | 判据 |
|-|-|-|
| 1 | inheritance_chain | 每页 slide rels 指向 slideLayout，layout rels 指向 slideMaster |
| 2 | slide_count_match | pptx 页数 == build_log.slide_count |
| 3 | title_position | 同一版式组内标题 top 极差 ≤0.06in |
| 4 | footer_presence | 非 title/closing 页有来源页脚 |
| 5 | footer_presence_pagenum | 非 title/closing 页有页码 |
| 6 | footer_position | SourceFooter/PageNum 的 top 极差 ≤0.02in |
| 7 | font_size_floors | 所有 run ≥8pt；标题占位符 run ≥20pt |
| 8 | runs_have_ea_latin | 每个 run 的 rPr 同时含 `<a:latin>` 与 `<a:ea>` |
| 9 | no_empty_placeholders | 无空占位符残留 |
| 10 | picture_aspect | 裁剪感知显示宽高比 vs 源图误差 ≤1%；短边 <2.0in 仅 warning |
| 11 | contrast | 显式颜色的 run 对白底 WCAG 2.1 对比度：普通文本 ≥4.5，大字（≥18pt 或 ≥14pt 粗体）≥3.0 |
| 12 | notes_present | 非 title/closing 页有讲稿备注 |

对比度公式：相对亮度 `L = 0.2126R+0.7152G+0.0722B`（sRGB 线性化），
`ratio = (L1+0.05)/(L2+0.05)`，白底 `L2=1`。正文色默认 #1F1F1F（15.8:1）、页脚 #595959（7.0:1）。

## 7. 证据映射与实测验证（06 + 本地验证）

- `06_evidence_map.py`（schema 2.0）合并 mainline / deck_spec / build_log / render_report /
  consistency_report：逐页 claim+src、图（含 `figures[]` 列表）、备注、渲染 token 覆盖率与
  violations 数；检查 A 每页有来源、B 图号双向一致、C 数字与论文全文（去千分位）逐 token 比对、
  D 备注、E deviations 记录、F 预览存在；并把 render violations 与 lint failures 并入 issues。
- 本地合成案例（8 页 mock 模板/论文）：渲染 8/8 页、violations=0、token 覆盖率 1.0、
  lint 12/12、evidence issues=0；预测-实测正文行跨度页均误差 0.1%（逐页 0.1–0.2%）。
- 对抗用例（A7–A16，`bohrium/local-test/test_report.json`）9/9 通过：
  长标题降至 24pt/3 行（R-TITLE-SHRINK）；16:9 图入 1.11 容器 cover 裁切左右各 0.1876、
  aspect_ratio_error=0；2 图堆叠/4 图 2×2 网格 cell 互不重叠；缺失字体回退
  FontDoesNotExist-XYZ→Calibri、NoSuchCJK-XYZ→Noto Sans SC 并记录；浅黄 #FFF2A8 被 contrast
  检查捕获（1.13 < 3.0）；无渲染器时 exit 2 + render_unavailable 且无假预览；数字 99.9 被 06 报出；
  3 条超长 bullet 经 2 轮 R3-SPLIT 收敛为 3 页；中/英/多要点三页预测-实测跨度误差 0.00–0.08%。
- 实测细节：PowerPoint 文本行距实证为 `1.20×size`（PNG 行剖面 18pt→21.6pt），段间距为
  母版 `spcBef=20%` 行高 + 构建写入的 `space_after=6pt`（18pt 单行 bullet 段落 pitch=31.9pt）。
- 幂等性：`pptxlib.normalize_zip` 归一化 OOXML 包 zip 条目时间戳；同一 spec、同一输出路径重复
  构建 04，`deck.pptx` 与 `build_log.json` 的 SHA-256 完全一致（本地已验证）。
- A12/A14 等用例的渲染走本地 `RENDER_HOOK`（PowerPoint COM 导出 PDF），与容器内 soffice 路径
  共用同一份 bbox/token 解析代码；hook 仅存在于本地测试夹具，不进入 Skill 提交包。

## 8. deviation 与 schema 字典

`build_log.json`（schema_version 2.0）每页记录：`layout`、`master`、`title_fit`、`fit`
（`box_xywh_in`、`est_h_in`、`overflow`、`sizes`、`rule`、`paragraphs`）、`figures[]`
（`cell`、`placed.fit`、`placed.crop`、`placed.aspect_ratio_error`）、`decisions`（规则号）、
`deviations`、`footer`、`notes_len`。

deviations 取值：`template_unavailable`、`template_parse_error`、`layout_missing→<name>`、
`title_placeholder_missing`、`body_placeholder_missing`、`picture_placeholder_missing`、
`body_ph_resized_to_*_for_figure`、`title_shrunk:<a→b>`、`title_overflow_unresolved:size=… lines=…`、
`size_shrunk:[…]→[…]`、`overflow_remains:est=…in>box=…in`、`cover_not_supported_fallback_contain`、
`figure_missing:<file>`、`picture_placeholder_missing`（多图/无占位符时）。

`render_report.json`（schema_version 2.0）字段：`status`、`render_engine`、`page_count_pptx/pdf/match`、
`page_size_pt`、`fonts_requested/used`、`font_substitutions`、`per_page[]`、`violations[]`、
`notes_present_pages`、`issues`。`consistency_report.json`：`checks[]`（id/name/passed/failed_count/
failures/details）、`summary`。`repair_log.json`：`rounds[]`、`converged`、`status`、`final_spec`。

## 9. 已知限制

- 字体度量依赖本机字体文件；容器无对应字体时按偏好链回退并标注，预测-实测误差阈值放宽到 15%
  并写入 uncertainty（本机实测 0.1–0.2%）。
- 行高模型 1.20×size 与 20% 段前距来自标准 Office 母版与 PowerPoint 渲染校准；若模板母版
  自定义了段前距或行距，模型未解析该覆盖，可能产生偏差（以 05 实测与修复循环兜底）。
- `pdftotext` 的 CJK 纵向 bbox 为 FontBBox 膨胀值，纵向边界以 bbox 中心判定；若某字体 FontBBox
  极端异常，可能影响 `text_in_margin` 的边界判定（`body_box_overflow` 用行中心估计更稳）。
- 图片越界检查需 PyMuPDF；容器未装时该项跳过并在 issues 记录，其余检查仍执行。
- 修复循环实现 R1 缩字与 R3 拆页；R2 换布局在规划阶段按角色/占位符选择，不动态重排；
  R4 cover 裁切与 R5 字体替换在构建期固定一轮完成（写入 build_log）。
- pptx_min 兜底无备注、无模板继承、cover 退化为 contain（如实记录）。
- 4 图 2×2 网格的短边可能 <2.0in（属正常网格尺寸，lint 仅 warning）。
