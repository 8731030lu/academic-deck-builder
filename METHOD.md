# METHOD.md — 方法与规则细则 v5.0（供复核、复用与维护）

本文件说明 academic-deck-builder v4 的方法、公式、规则号与阈值；全部规则同时内置于 `scripts/`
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
Liberation Sans → DejaVu Sans → Noto Sans。CJK 判定用 `_font_cjk_capable()`：先查文件名/族名
提示词（`CJK_HINTS`），不命中则用 Pillow 载入该字体测 U+4E2D 宽度——CJK 字体约 1.0em（20pt→20），
拉丁字体的 notdef 为 0.5–0.75em（Calibri 10、Arial 15）会被拒；`fc-match` 对缺失 CJK 候选返回的
拉丁字体同样按实测拒绝。请求的 ea 字体若无 CJK 覆盖则替换为回退 CJK 字体。每次替换写入
`MetricsEngine.substitutions`。

**PDF 图盘点回退（02）**：有 PyMuPDF 时用 `get_images`/`get_image_rects`；无 PyMuPDF 时用 pypdf
`ContentStream` 解析页面内容流，维护 q/Q/cm 仿射矩阵，遇到图片 XObject 的 `/Name Do` 时把单位
正方形经 CTM 变换得到 PDF pt bbox（top-left 约定），按 SHA-1 去重把图片保存到
`WORKDIR/figures/fig-pNN-*.png`，写入 `pages[].images[]` 与 `figures[]`（`source=pypdf`、
`bbox_source=pypdf_content_stream`、`file`/`px`/`size_pt`）；`figure_extraction` 记录来源。
若内容流解析失败则 figures 为空并如实记 `none`（预览图仍可人工裁切）。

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
| R-TITLE-OK | 首选字号（默认 28pt）下 `lines≤3` 且 `H_title≤0.92×box_h` | 保持 |
| R-TITLE-SHRINK | 首选放不下，沿 28→24→20 阶梯降档后满足 | 记录新字号/行数/高 |
| R-TITLE-OVERFLOW | 20pt 仍放不下 | `fits=false`，04 记 deviation `title_overflow_unresolved` |
| R-BODY-OK | 起始字号 [18,16,14] 下 `H ≤ 0.92×box_h` | 保持 |
| R-BODY-SHRINK | 超过 92% 盒高，整页各层 −2pt/步（不低于 [14,12,12]）后满足 | 记录 `shrunk_from` |
| R-BODY-OVERFLOW | 触地板仍 `H > 0.92×box_h` | `overflow=true`，交修复循环（R2 紧凑或 R3 拆页） |
| R-FIG-CONTAIN | 单图 `fit=contain` | 等比缩放居中 |
| R-FIG-COVER | 单图 `fit=cover` | 真实裁切（见 §4） |
| R-FIG-GRID | `figures` 数量 ≥2 | 2 图按区域宽高比选 2×1 或 1×2；3–4 图 2×2；间距 0.15in，图注条 0.30–0.32in |

`layout_planner.py` 的 CLI 用名义盒子给出快速计划（`layout_plan.json`）；04 在真实占位符几何上
（title/body 占位符实际 left/top/width/height，图文并排时 body 收窄到 `0.52×slide_w − 0.75`）
重新调用同一 `plan_title/plan_body` 函数，结果写入 build_log（`title_fit`/`fit`）。
v4 的 `FIT_RATIO=0.92` 给字体替换/渲染器差异留 8% 纵向余量。v5 已在 Windows LibreOffice 26.8.4.1
上实测：14/18/20/24pt 的行距因子均为 1.20×字号，与模型一致；4 行段落预测跨度 0.90in 与实测 0.90in
一致；段落 pitch 模型 31.92pt 对实测 31.2pt（偏保守约 2.3%）。Linux 容器/字体集差异仍属未验证边界，
因此保留 0.92 安全系数（详见 `references/CALIBRATION.md`）。

**原生表格（v4；v5 多行表头/合并）**：`deck_spec` 的 `table: {headers, rows, src, col_widths,
merges?, align?, font_size?}` 由 04 在内容区生成可编辑原生表格：
- `headers` 可为字符串数组（单行表头）或二维数组（多行表头）；`rows` 为二维数组；
- `merges: [{r1,c1,r2,c2}]` 为 0 基矩形（含表头行），04 先 `cell.merge()` 再写文本/样式；
- `align` 可为 `l/c/r` 或逐列列表；表头填充模板 accent1 并按亮度自动选字色；
- v5 按列宽与文本长度迭代估算字号（默认上限 13、`font_size` 可覆盖，最高 16、地板 8pt）与行高，
  估算超框时记 `table_may_overflow:est=…in>box=…in`；行高上限 0.42in，长单元格换行；
- 与 bullet 同页时正文框缩到上半区、表格占下半区；与图片同页时表格跳过并记 deviation
  `table_skipped_with_figures`；`pptx_min` 退化为文本行（多行表头合并为一行）并记
  `table_simplified_to_text`。06 将多行表头展平后与单元格拼成 claim 做全文/页级数字核对。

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
- **题注裁切回退（v5）**：`02` 在已有真实图片（非整页、bbox 在页内）的页面跳过裁切；对无图片
  的矢量图页或扫描/混合页，用 `pdftotext -bbox` 聚类文字行，定位 `Fig./Figure/图 N` 题注行，
  取题注上方、最后一条正文密行（≥4 词或 ≥24 字符）以下的区域为裁切框，列范围取题注 x 范围
  （过窄则整栏 5%–95%），`pdftoppm -png -r 150` 渲染整页后按 150dpi 裁剪保存为
  `fig-pNN-crop-figN.png`。记录 `source=page_crop`、`bbox_source=caption_anchor`、`bbox`、
  `size_pt`、`px`、`ref`、`caption`、`confidence=0.5`、`needs_review=true`；属于启发式，
  Agent 必须复核边界；`figure_extraction` 变为 `page_crop` 或 `pypdf_fallback+page_crop`。
- 整页图片（bbox 面积 >75% 页面）记入 `full_page_images` 并从 figures 排除，避免扫描页整页图
  被当作插图，同时允许题注裁切继续工作。
- 缺图/坏图：灰色占位框 `[图缺失: Fig.X - 来源]`，evidence_map 标 missing，不替换、不伪造。
- 图号：正文引用的 `Fig. N/图 N` 必须存在于 mainline.figures（06 B 检查）；已放置的图必须在
  标题/图注/bullet 中至少被引用一次（06 双向检查）。

## 5. 渲染实测（05_render_check.py）

- 渲染器优先级：`--pdf <path>`（复用已有 PDF）→ `soffice --headless --convert-to pdf` →
  环境变量 `RENDER_HOOK`（本地测试钩子，非容器路径）。两者都不可用 → `status=render_unavailable`，
  退出码 2，**不生成假预览**。v5 的 soffice 调用附加输出目录内独立
  `-env:UserInstallation=<OUTDIR>/.lo_profile`，避免连续渲染 profile 锁冲突；`soffice` 通过
  PATH 中的 `soffice`/`libreoffice` 发现（`SOFFICE_BIN` 可显式指定，若设置则优先）。
- 预览：`pdftoppm -png -r 110` → `pages/page-*.png`；`--no-previews` 跳过预览（修复循环中间轮
  省时，避免 “no previews” 误记 issue）；页数：pypdf 读 PDF 页数 vs pptx 页数。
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

每轮：写 `deck_spec_roundN.json` → 04 构建 → 05 渲染实测（带 `--no-previews`）→ 读
`violations` + `fit.overflow`。
- 04 构建失败 → 立即 `status=build_failed`（不再对旧 deck 运行 05）。
- 无违规且无 overflow → `converged`。
- 渲染不可用 → 停止，`status=render_unavailable`（不伪造收敛）。
- 只有 **overflow/margin 类**违规（`body_box_overflow`/`text_out_of_page`/`text_in_margin`）或
  `fit.overflow` 才触发修复；`text_missing`/`empty_page`/`image_out_of_page` 等非版式违规不缩字
  不拆页，直接记 `unresolved`（note 记录违规类型），避免把原本合法版式修坏。
- 违规的 `page` 是物理页序：按当前 spec 的 slide id 顺序映射回 slide id（id 非连续也正确）。
- 对有 overflow 的页：
  - **R1-SHRINK**：`fit.sizes` 中任一层 > 地板（[14,12,12]）→ 整页各层 −2pt，写 `body_sizes`；
  - **R3-SPLIT**：已触地板且 `len(bullets)>1` → 若 `len(slides)+1 <= --max-slides` 则按中点
    `k=(n+1)//2` 拆两页，保序；次页标题加「（续）」（已有后缀不重复）；`figure/figures/layout`
    只留前页；全部 slide id 重排 1..N；若超过 `--max-slides`（来自 CLI / `CASE_MAX_SLIDES` /
    case.json `slide_count`）→ **禁止拆页**，记 `R-UNRESOLVED reason=max_slides_reached`；
  - **R-UNRESOLVED**：单 bullet 仍溢出 / 无 bullet 可拆 / 拆页超页数硬限 → 记录，不静默通过；
  - 若本轮没有任何能改变 spec 的动作（全为 R-UNRESOLVED）→ 立即停止为 `unresolved`，不空转重渲染。
- 最多 `--max-rounds 2` 轮修复（共 3 次构建+渲染）；结束后若状态为 converged/unresolved 且 PDF
  存在，用 `05 --pdf` 复用最后一次 PDF 刷新报告与预览一次（只跑一次 pdftoppm）。
- 输出 `repair_log.json`（每轮 violations/overflow_slides/overflow_type_slides/actions/slide_count、
  converged、max_slides、final_status）与 `deck_spec.repaired.json`；`status` ∈
  {converged, unresolved, render_unavailable, build_failed}。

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
| 11 | contrast | 显式颜色的 run 对 **deck 实际背景** WCAG 2.1 对比度：普通文本 ≥4.5，大字（≥18pt 或 ≥14pt 粗体）≥3.0；details 记录 background/source |
| 12 | notes_present | 非 title/closing 页有讲稿备注 |

对比度公式：相对亮度 `L = 0.2126R+0.7152G+0.0722B`（sRGB 线性化），
`ratio = (L1+0.05)/(L2+0.05)`。背景 `L2` 由 `common.read_theme_and_bg(DECK)` 解析主题 clrScheme
与母版 `<p:bg>`（solidFill/schemeClr/bgRef）；图片/渐变背景无纯色信息时回退白色并在 details 标记
source=default（build_log 有 background 时兜底）。04 的颜色策略：浅底用主题 `dk1`（默认 #1F1F1F，
对比度 15.8:1），深底（相对亮度 <0.40）改用主题 `lt1`（默认 #FFFFFF）；若与背景对比度 <4.5 再
回退纯黑/纯白；页脚/图注浅底 #595959（7.0:1）、深底 #D9D9D9；副标题浅底 #404040、深底 #E7E6E6；
主题 accent1 保留记录（build_log.colors.accent）。

## 7. 证据映射与实测验证（06 + 本地验证）

- `06_evidence_map.py`（schema 2.0，v4 扩展）合并 mainline / deck_spec / build_log / render_report /
  consistency_report：逐页 claim+src、图（**`figures[]` 列表完整写入，`figure` 保留首图兼容**）、
  备注、渲染 token 覆盖率与 violations 数；检查 A 每页有来源、B 图号双向一致（文本提及的图号在
  mainline.figures，且每张放置的图都在标题/图注/bullet 被引用）、C 数字与论文全文（去千分位）
  逐 token 比对、**C2 页级定位**、D 备注、E deviations 记录、F 预览存在；并把 render violations 与
  lint failures 并入 issues。
- C2 页级定位规则：从 src 解析 `p.3`/`pp.2-4`/`p.1, p.4`/`第3-4页`/`page 3`（范围与逗号列表展开），取
  `pdf_report.pages[].text`（02 存的单页全文；旧报告只有 600 字 preview 时按预览）合并文本，
  compact 规范化（保留 0-9a-z/CJK）。claim 中长度 ≥2 且非平凡的数字 token 必须出现在所引页文本；
  中文页（≥20 CJK 字）额外计算 claim 的 CJK bigram（+长度≥4 英文词）覆盖率，单元数 ≥6 且覆盖率
  <0.12 → warning。**v4 分层**：若所引页文本不完整/过短（`page_reliable=false`，例如旧 preview
  或扫描残页），页级数字缺失与 weak_text 只写 `warnings`，不进入 `issues`；完整可信页仍为 issue。
  逐条写 `slide.src_checks[]`（pages、pages_available、page_reliable、numbers_checked、
  numbers_missing、text_coverage、supported），顶层 `src_checks` 汇总 claims/with_page_locator/
  page_checked/numbers_checked/numbers_missing/numbers_missing_warned/weak_text_claims/warnings；
  `coverage.page_level_sources` 表示至少一条通过页级核对。表格单元格作为 `kind=table` claim 纳入。
- v4 本地合成案例（8 页 mock，经 09_finalize）：status=success、渲染 8/8、violations=0、token
  覆盖率 1.0、lint 12/12、evidence issues=0（warnings 可保留在 result.evidence_warnings）；
  src_checks 全部 claim 页级核对、numbers_missing=0。
- v4 测试 A7–A29（`bohrium/local-test/test_report_v4.json`，22/22）：v3 的 A7–A26 19 项全回归；
  v4 新增：A27 原生表格（shape 为 table、表头 accent、表格数字页级核对通过）；A28 页码范围
  `pp.3-4` 可核对、不完整页 92.7 缺失降为 warning 且 `numbers_missing_warned≥1`；A29 旧 deck
  subtitle 保留、多图进 `figures[]`、notes 保留。
- v3 历史测试 A7–A26 19/19（`test_report_v3.json`）与平台 attempt 172242 71.0/100（partial）保持记录，
  不再重复列出。
- 实测细节：PowerPoint 文本行距实证为 `1.20×size`（PNG 行剖面 18pt→21.6pt），段间距为
  母版 `spcBef=20%` 行高 + 构建写入的 `space_after=6pt`（18pt 单行 bullet 段落 pitch=31.9pt）。
- 幂等性：`pptxlib.normalize_zip` 归一化 OOXML 包 zip 条目时间戳；同一 spec、同一输出路径重复
  构建 04，`deck.pptx` 与 `build_log.json` 的 SHA-256 完全一致（本地已验证）。
- A12/A14 等用例的渲染走本地 `RENDER_HOOK`（PowerPoint COM 导出 PDF），与容器内 soffice 路径
  共用同一份 bbox/token 解析代码；hook 仅存在于本地测试夹具，不进入 Skill 提交包。

## 8. deviation 与 schema 字典

`build_log.json`（schema_version 2.0）每页记录：`layout`、`master`、`background`（hex/source/kind/
layout_override）、`colors`、`title_fit`、`fit`
（`box_xywh_in`、`est_h_in`、`overflow`、`sizes`、`rule`、`paragraphs`）、`figures[]`
（`cell`、`placed.fit`、`placed.crop`、`placed.aspect_ratio_error`）、`table`（rows/header_rows/
cols/merges/size_pt/est_h_in/native）、`decisions`（规则号）、`deviations`、`footer`、`notes_len`；
顶层含 `colors`（dk1/title/body/subtitle/footer/caption/accent/background）与 `background`
（hex/source/kind/stops/sample_rgbs/layout_backgrounds/dark_follow_lt1）。

`pdf_report.json`（02 v5）：`pages[].text` 存单页全文（≤20000 字符）供 06 C2 使用；
`text_preview` 保留 600 字兼容；`figure_extraction` ∈ {pymupdf, pypdf_fallback, page_crop,
pypdf_fallback+page_crop, none}；`figures[]` 含 `page/bbox/size_pt/px/file/source/bbox_source`，
题注裁切另含 `ref/caption/confidence/needs_review`；整页背景图单列 `full_page_images[]`。

**背景解析与回填（v5）**：`common.read_theme_and_bg` 解析母版/版式/逐页背景层次：
- 支持 `solidFill`（含 schemeClr）、`gradFill`（收集各 gs 色标，返回均值与 stops）与 `blipFill`
  （经关系解析图片 part，Pillow 64×64 缩放计算均值与亮度 p10/p90 样本）；
- 版式/页面存在 `<p:bg>` 时覆盖母版；返回 `layouts{name: info}` 与 `slides[]`（按 presentation
  顺序）；04 按每页所用版式背景选择文字颜色，并按全部样本的最坏 WCAG 对比度在 lt1/dk1/白/黑候选中
  选最优；
- python-pptx 保存时只保留 solid 背景并丢失 gradient/image 背景；04 保存后由
  `restore_template_backgrounds` 从模板回填 master/layout `<p:bg>`、图片关系与媒体 part
  （必要时补 `[Content_Types].xml`），确保输出 deck 视觉与解析一致。

`09_finalize.py` 产出：`result.json`（标准字段 + `main_result.slide_count_target/slide_count_ok/
backend/render_engine/repair_rounds/repair_status/lint_failed/evidence_issues/source_checks/
artifacts_copied/elapsed_s`；`output_contract` 全部键放顶层，`slide_count` 用实测值）与
`finalize_stages.json`（每 stage 的 code/elapsed_s/ok/tail、总 elapsed、最终 status）。

deviations 取值：`template_unavailable`、`template_parse_error`、`layout_missing→<name>`、
`title_placeholder_missing`、`body_placeholder_missing`、`picture_placeholder_missing`、
`body_ph_resized_to_*_for_figure`、`title_shrunk:<a→b>`、`title_overflow_unresolved:size=… lines=…`、
`size_shrunk:[…]→[…]`、`overflow_remains:est=…in>box=…in`、`cover_not_supported_fallback_contain`、
`figure_missing:<file>`、`picture_placeholder_missing`（多图/无占位符时）。

`render_report.json`（schema_version 2.0）字段：`status`、`render_engine`、`page_count_pptx/pdf/match`、
`page_size_pt`、`fonts_requested/used`、`font_substitutions`、`per_page[]`、`violations[]`、
`notes_present_pages`、`issues`。`consistency_report.json`：`checks[]`（id/name/passed/failed_count/
failures/details）、`summary`。`repair_log.json`：`rounds[]`（含 `overflow_type_slides`、
`slide_count`、`actions[].rule/reason`）、`max_slides`、`converged`、`status`、`final_spec`、
`final_report_refreshed`。

## 9. 已知限制

- 字体度量依赖本机字体文件；容器无对应字体时按偏好链回退并标注，预测-实测误差阈值放宽到 15%
  并写入 uncertainty（本机实测 0.1–0.2%）。
- 行高模型 1.20×size 与 20% 段前距来自标准 Office 母版与 PowerPoint 渲染校准；若模板母版
  自定义了段前距或行距，模型未解析该覆盖，可能产生偏差（以 05 实测与修复循环兜底）。
- `pdftotext` 的 CJK 纵向 bbox 为 FontBBox 膨胀值，纵向边界以 bbox 中心判定；若某字体 FontBBox
  极端异常，可能影响 `text_in_margin` 的边界判定（`body_box_overflow` 用行中心估计更稳）。
- 图片越界检查需 PyMuPDF；容器未装时该项跳过并在 issues 记录，其余检查仍执行。
- 修复循环实现 R1 缩字、v4 R2 紧凑（最大页数下允许 11/10/10pt）与 R3 拆页；布局级换版在规划阶段按
  角色/占位符选择；R4 cover 裁切与 R5 字体替换在构建期固定一轮完成（写入 build_log）。页数达到
  `slide_count` 硬上限且紧凑重排仍溢出时 R3 不拆页，可能留下 `unresolved`（由模型精简内容后重跑）。
- 背景解析（v5）支持母版/版式/逐页 solid、schemeClr、gradient 与图片背景；渐变/图片以均值与
  p10/p90 样本近似整体（未对渐变每个像素/图片局部高亮区域做逐点对比）；若图片含局部亮斑/暗斑，
  WCAG 仍可能低估局部对比度。python-pptx 会丢失渐变/图片背景，04 通过 zip 级回填模板
  master/layout `<p:bg>` 与媒体关系修复；若模板存在多个母版或幻灯片级旧背景，回填按部分路径匹配，
  仅回填模板中实际存在的 master/layout 部分（新幻灯片继承版式，不复制旧示例页背景）。
- 06 C2 的页级核对依赖 `02` 的 `pages[].text`；旧报告仅有 600 字 preview 或页面文本过短时
  `page_reliable=false`，页级差异降为 warning（避免假阴性，但也可能漏检真实错引）；
  中文覆盖率阈值（0.12）是宽松防错阈值，不是语义蕴含判定，改写较大的合理 claim 落到 warning。
- v5 原生表格支持多行表头与合并单元格，但仍只支持无图页面（与图同页会被跳过并记 deviation）；
  字号/行高为基于字符数与列宽的估算（8pt 地板），行多或长单元格仍可能溢出（记录
  `table_may_overflow`），由 05 渲染检查与人工精简兜底；pptx_min 下表格退化为文本行。
- 题注裁切是启发式：依赖 PDF 有可提取的 `Fig./Figure/图 N` 文字与上方最后一条正文密行，
  多图同页只取前两个题注、双栏多图或图内长标签可能裁切不准；结果始终 `needs_review=true`，
  Agent 应复核图片边界后再放入 deck。扫描件若无文字层（无 OCR），无法定位题注，不会产生裁切。
- 09_finalize 假设 01/02/03 与 mainline.json 已由前序阶段写入 WORKDIR；缺 case.json 时会标
  partial 并列出原因；若未安装 python-pptx，04 退到 pptx_min，09 会因 inheritance=false 把
  status 降为 partial（如实反映模板继承缺失）。
- pptx_min 兜底无备注、无模板继承、cover 退化为 contain（如实记录）。
- 4 图 2×2 网格的短边可能 <2.0in（属正常网格尺寸，lint 仅 warning）。
- LibreOffice 校准已在 Windows 26.8.4.1 上完成（行距因子 1.20×字号；14/18/20/24pt），但平台
  Linux 容器版本/字体集与 PowerPoint COM 路径仍可能有字体替换差异；校对数据见
  `references/CALIBRATION.md`。A30 在真实 soffice 上通过，但仅在当前 Windows 环境与 mock 模板上验证。
  无 PyMuPDF 时 `02` 走 pypdf 内容流回退（mock 论文 6 页检出 p.3/p.4 两图；A25 已验证）；
  内容流解析只覆盖标准 q/Q/cm/Do 常见生成器输出，复杂裁剪/表单 XObject 可能无 bbox，此时可用
  题注裁切回退（若存在文本题注）。
- 真实 base-Agent 对照尚未运行：`AGENT_BENCHMARK.md` 定义同模型/同工具/同预算/≥3 次重复的配对
  协议与 85 分自动 + 15 分盲评 rubric；`compare_agents.py` 仅通过合成自测，naive baseline 不冒充
  base Agent。
- `ensure_pptx` 无 python-pptx 时最多尝试 pip 安装 35s（`--timeout 10 --retries 0`，
  `PPTX_PIP_TIMEOUT` 可调，`PPTX_NO_PIP=1` 跳过），随后降级 pptx_min。
