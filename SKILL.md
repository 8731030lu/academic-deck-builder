---
name: academic-deck-builder
description: >-
  Turn research material (paper PDF, figures, optionally an existing starting
  deck) into an editable academic PowerPoint presentation on a GIVEN template,
  with real master/layout/placeholder inheritance, page-level claims and source
  locators, speaker notes, measured font metrics for title/body fitting,
  aspect-preserving figure placement (true cover crop, 1x2/2x2 figure grids),
  rendered PDF/PNG verification (bbox overflow, token coverage), a bounded
  repair loop that respects the hard slide-count ceiling, page-level source
  support checks, template-background-aware text colors, a whole-deck
  consistency lint, and a one-command finalizer (09_finalize.py) that runs the
  whole pipeline and writes result.json with all output_contract fields. Use
  whenever the task asks to organize a paper or research material into
  template-conformant slides ("学术 PPT 模板与格式适配", slide deck from paper,
  adapt an old deck onto a new template, layout/format adaptation of academic
  presentations).
---

# Academic Deck Builder v3：论文/材料 → 模板化可编辑学术 PPT（度量版式 + 渲染实测闭环 + 一键收尾）

本 Skill 把「论文或研究材料」组织成结构清楚、证据可追溯、可编辑、真正套用指定模板的学术汇报
PPTX，并交付渲染件与逐页证据映射。它只保证三件事：**模板真套用**（母版→版式→占位符继承可查）、
**内容与源材料对得上**（文字/数字/图号逐页可核）、**版式与导出结果可实测可复跑**（真实字体度量 →
构建 → PDF bbox/token 实测 → 修复循环 → 全册 lint，全部落盘）。

## 1. 硬性规则（任何阶段违反即视为失败）

1. **只认真实文件**：一切事实、数字、图表号只从 `/input` 下的实际文件复制；文件里没有的内容
   一律不写。不允许按文件名或领域标签猜内容。
2. **每页一个主张**：正文 bullet 每条 ≤ 25 词，每条必带 `src`（来源定位：页码/章节/图表号，
   如 `p.3 §2.2 Fig. 1`）。数字原样引用，不改写。
3. **模板优先**：内容写入模板版式的真实占位符；占位符缺失才自建文本框，并把原因写进
   build_log 的 deviations。禁止"把整段论文粘进默认文本框"。
4. **字号阶梯与地板**：标题按 28→24→20pt 阶梯缩字（最多 3 行，地板 20pt）；正文按 [18,16,14]
   阶梯每步 2pt 缩到地板 [14,12,12]。预测溢出触底仍溢出时，由修复循环拆页或精简，
   绝不越过地板、绝不静默裁剪；**拆页不得突破 case.json 的 slide_count 硬上限**（脚本以
   `--max-slides` 拦截，超限时如实标 unresolved/partial，不偷偷加页）。
5. **图片只等比**：`contain` 居中留白；`cover` 用真实 crop（crop_left/right/top/bottom）铺满容器，
   禁止自由拉伸；多图走 1×2 / 2×2 grid（等间距、图注统一 11pt）；图号沿用论文原图号，
   正文引用与图注一致。lint 对短边 <2.0in 的图片给出 warning。
6. **字体与颜色跟随模板**：中英文字体分开指定（每个 run 同时写 latin + ea）。优先主题字体；从
   `env_report.json` + 本机字体索引/fc-match 判定是否安装、是否有 CJK 覆盖；缺失或无 CJK 覆盖
   即替换并在 `build_log.font_substitutions` 与 result.json.change_log 记录。文字/页脚颜色按模板
   母版背景亮度选择主题 `dk1`（浅底）或 `lt1`（深底），并保证与背景对比度 ≥4.5；主题
   `accent1` 保留在 build_log.colors 中。深色模板不得硬写深色字。
7. **渲染必须实测**：pptx → PDF → 逐页 PNG；校验页数、PDF 文本 bbox 越界/版心溢出、
   逐页 token 覆盖率（≥98%）、图片 bbox（fitz 可用时）、notes 回读、字体替换；
   实测 `violations` 交 `08_repair_loop.py`（最多 2 轮）或人工修正：只有
   `body_box_overflow/text_out_of_page/text_in_margin` 触发缩字/拆页，`text_missing/empty_page/
   image_out_of_page` 不触发错误缩字拆页（直接 unresolved 交由模型修）；仍未解决则如实标 partial。
8. **全册一致性 lint**：标题位置、页脚/页码、字号地板、run 字体、空占位符、图片比例、
   WCAG 对比度（按模板实际背景计算：正文 ≥4.5:1，大字 ≥3:1）、notes 共 12 项检查，报告
   `consistency_report.json`。
9. **中间产物随时落盘**（/app/work），最终产物只放 /app/output；失败也交部分结果并如实标注。
   **优先用 `09_finalize.py` 一键收尾**：它依次跑 metrics→planner→08 修复循环→05 终检→07 lint
   →06 证据映射，复制全部中间件到 /app/output，并自动写 result.json（含 output_contract 全字段、
   页数约束校验与 status/uncertainty/change_log）。
10. **时间纪律**：900 秒 / 64 次模型请求（本 Skill 自约束单案例 ≤12 次模型请求）。
    脚本承担全部机械工作，模型只做：读文件、写 mainline.json、写 deck_spec.json、按需目检 PNG、
    运行 `09_finalize.py` 并根据 result.json/evidence_map.json 的 issue 修 spec 后重跑。
11. **诚实**：状态只写 success/partial/failed；不确定性、缺失材料、运行失败分别说明；禁止伪造
    分数、软件状态或科学数据。

## 2. 运行时契约

- 输入：`/input/case.json`、`/input/task.md` 及材料（论文 PDF、模板 PPTX、图目录、可能存在的旧
  deck）。`case.json` 若含硬约束（`slide_count`/`audience`/`duration_min`/`template`/`paper`/
  `figures`/`existing_deck` 等键）必须遵守；若含 `output_contract`/`expected` 字段，result.json
  必须原样包含其全部键名并填值。
- 工作目录：`/app/work`（中间产物）。输出目录：`/app/output`（最终产物）。
- 本 Skill 脚本目录：`S=/skills/weekly-skill/scripts`。以下命令统一用
  `python3 $S/0X_xxx.py`（Windows 环境用 `python`）。
- 脚本均为确定性输出、可重复运行（同一输入重复跑结果一致，幂等）。

## 3. 执行流程（按顺序，每阶段后检查输出）

### Phase 0 环境探测（1 次请求）
```bash
python3 $S/01_env_probe.py /app/work
```
读 `/app/work/env_report.json`：`pptx`/PIL/pypdf/fitz 版本、`soffice`/`pdftotext`/`pdftoppm`/
`pdffonts`/`fc-match`/`fc-list` 是否存在、字体清单。若无 `pptx` 模块，先尝试一次
`python3 -m pip install --quiet python-pptx`（脚本内置该逻辑并缓存结果）；仍不可用则全程走
pptx_min 兜底（见 §5-1）。

### Phase 1 输入解析（1–2 次请求）
读 `/input/case.json` 与 `/input/task.md`；列出 `/input` 全部文件（含子目录）。提取硬约束、
`output_contract` 键名、模板/论文/图/旧 deck 路径。若 `case.json` 缺失：状态记 `partial`，凭
task.md 继续。

### Phase 2 论文盘点（1 次请求 + 通读）
```bash
python3 $S/02_pdf_inventory.py /input/<paper.pdf> /app/work
```
读 `pdf_report.json`：页码、每页文本预览与完整单页文本 `text`（供 06 做按页定位校验）、figure 清单（页/bbox）、`low_text_pages`。
若全文 <300 字符（扫描件）：对 `/app/work/pages/` 预览图逐页 OCR（`tesseract <png> <out> -l eng+chi_sim`），
OCR 文本存 `/app/work/ocr/`。通读全文，记录：研究问题、方法、关键结果（数字）、局限性、
全部图表号及其页码定位；**通读后的内容不进 deck 前，先看 Phase 2 的 `full_text` 而非凭印象**。

### Phase 3 主线提取 → `/app/work/mainline.json`（1–2 次请求）
用 read 工具通读论文文本后写：
```json
{
  "case_id": "<case.json 中的 case_id>",
  "question": "一句话研究问题", "question_src": "p.1 §Abstract",
  "methods": [{"name": "...", "src": "p.2 §2.1"}],
  "results": [{"claim": "关键结果陈述（含原样数字）", "value": "数字", "src": "p.4 §3.1 Fig. 2"}],
  "limitations": [{"text": "...", "src": "p.6 §Discussion"}],
  "figures": [{"ref": "Fig. 1", "page": 3, "file": "fig-001.png", "caption_src": "p.3"}],
  "talk_order": ["title", "background", "methods", "result1", "result2", "closing"]
}
```
每条 claim 的 `src` 必须是真实页码/章节；不确定就写近似并放入 `uncertainty`。

### Phase 4 模板盘点（1 次请求）
```bash
python3 $S/03_template_inspect.py /input/<template.pptx> /app/work
```
读 `template_report.json`（+ `template_report.txt`）：版式清单、占位符类型/位置/提示文本、
主题字体（major/minor 的 latin+ea）、主题色。模板缺失或解析失败时按 §5-1 处置。

### Phase 5 页面设计 → `/app/work/deck_spec.json`（1–2 次请求）
设计规则：
- 页数与时长遵守 case 约束；无约束默认 10±2 页。结构：封面→背景与问题→方法→结果（每页一个主要
  结果，图随结果）→限制→结论/致谢。**case.json 的 slide_count 是硬上限**：spec 初始页数就按它设计，
  09/08 也不会拆出超过它的页。
- 每页 ≤5 bullets；标题 = 本页主张；`note` 写 30–60 词讲稿要点；`footer` 写"来源: p.X §Y"。
- 单图用 `figure` 块（`file/ref/caption/src/fit/side`）；多图用 `figures: [...]` 列表（2 图或 4 图
  自动走 grid，见 §4）。
- deck_spec.json 结构（完整 schema 见 METHOD.md，必填：id/role/title/bullets[].text+src）：
```json
{"meta": {"audience": "", "duration_min": null, "author": "", "date": "",
          "font_latin": null, "font_ea": null, "font_title_latin": null, "font_title_ea": null,
          "title_size": 28, "body_sizes": [18, 16, 14]},
 "slides": [
   {"id": 1, "role": "title|agenda|section|content|two_col|figure|closing|blank",
    "layout": null, "title": "", "title_src": "",
    "bullets": [{"text": "", "level": 0, "src": "p.3 §2.2", "bold": false}],
    "figure": {"file": "/input/figs/fig1.png", "ref": "Fig. 1", "caption": "", "src": "p.4",
               "fit": "contain|cover", "side": "right|left|bottom|full"},
    "figures": [{"file": "/input/figs/fig2.png", "ref": "Fig. 2", "caption": "", "src": "p.4",
                 "fit": "contain|cover", "side": "right|full"}],
    "note": "", "footer": ""}
 ]}
```
- **旧 deck 适配模式**（case 提供 existing_deck 时）：
```bash
python3 $S/04b_deck_adapt.py /input/<existing.pptx> /app/work
```
读生成的 `deck_spec.json` 骨架与 `adapt_map.json`，把每条 bullet 的 `src` 按论文补齐、修正 role，
再进入 Phase 6。原 deck 的文字/数字/图片**原样搬运**，只改版式映射。

### Phase 6 一键收尾（推荐；1 次请求完成 6–8 全部确定性步骤）
```bash
python3 $S/09_finalize.py /input/case.json /app/work/deck_spec.json /input/<template.pptx> /app/output /app/work
```
- 09 依次执行 metrics → planner → 08 修复循环（04+05，最多 2 轮）→ 05 终检（复用 PDF 生成预览）
  → 07 lint → 06 证据映射；自动把全部中间件复制到 `/app/output` 并写 `result.json`（含 case_id、
  output_contract 全部字段、slide_count 校验、status/uncertainty/change_log、elapsed_s）。
- `case.json` 的 `slide_count` 会作为 08 的 `--max-slides` 硬上限，修复循环不会越限加页。
- 读 `/app/output/result.json`：
  - `status=success` → 完成（可再目检 `/app/output/pages/` 抽查封面/图页）；
  - `status=partial` → 看 `uncertainty`：证据 issue/页数不符/lint 失败 → 只改 `deck_spec.json` 对应页
    （src 页码/数字/标题/图号）后重跑 09；若只是 render_unavailable 或模板继承 false 无法修，
    保留 partial 如实交付；
  - `status=failed` → 读 `/app/output/finalize_stages.json` 找失败阶段，按 §5 处置后重跑 09。
- 舞台/排障需要定位到单脚本时，再按下面 6b–8 的分步命令运行（与 09 内部同一套脚本）。

### Phase 6b 分步调试：度量 → 版式计划 → 构建（可选，1–2 次请求）
```bash
python3 $S/layout_metrics.py /app/work/deck_spec.json /app/work/metrics_report.json /app/work/template_report.json
python3 $S/layout_planner.py /app/work/deck_spec.json /app/work/template_report.json /app/work/layout_plan.json
python3 $S/04_deck_build.py /app/work/deck_spec.json /input/<template.pptx> /app/output/deck.pptx /app/work
```
- `metrics_report.json`：字体解析路径（字体文件索引 + 可选 fc-match）、回退记录、每页标题/正文
  预测行数与高度；`layout_plan.json`：按规则号（R-TITLE-*/R-BODY-*/R-FIG-*）的版面计划（粗略估算，
  以 04 用真实占位符几何重算的结果为准）。
- 读 `/app/work/build_log.json`（schema_version 2.0）：
  - `title_fit`：标题字号/行数/高度/规则（R-TITLE-OK / R-TITLE-SHRINK / R-TITLE-OVERFLOW）；
    `fits=false` 的页 → 精简标题或拆页后重建；
  - `fit`：正文字号、预测高度、`overflow`、`box_xywh_in`；`overflow=true` 的页交 Phase 7b 修复循环；
  - `figures[]`：每张图的 `cell`、`placed`（`fit`、`crop`、`aspect_ratio_error`）；
  - `colors`/`background`：文字色（深色模板自动用主题 lt1）、页脚色、主题 accent 与母版背景 hex/source；
  - `deviations` 与 `font_substitutions`：逐条评估是否可接受，写入 result.json.change_log。

### Phase 7a 分步调试：渲染实测（可选，1 次请求）
```bash
python3 $S/05_render_check.py /app/output/deck.pptx /app/output
```
读 `/app/output/render_report.json`：
- `status`：`rendered` / `render_unavailable` / `render_failed`；`page_count_match`；
- `violations[]`（逐条 page + type + detail）：
  `text_in_margin`、`text_out_of_page`、`text_missing`（token 覆盖率 <0.98）、`empty_page`、
  `image_out_of_page`（PyMuPDF 可用时）、`body_box_overflow`（正文墨迹底超出版心占位符框）；
- `per_page[]`：`token_coverage`、`unmatched`、`predicted_body_span_in` vs
  `measured_body_line_span_in`（预测-实测偏差）、`notes_len`；
- `font_substitutions`（pdffonts 可用时）；`notes_present_pages`。
然后用 read_image 目检 `/app/output/pages/` 的 PNG：封面、每个图页、结语必看；页数 ≤12 时全看。
检查：文字溢出/越界、图片变形、字体缺字（豆腐块）、空白页、图注与正文引用错位。
（可选：若环境已有渲染好的 PDF，可加 `--pdf <path>` 复用；否则默认调用 soffice。
中间轮次可加 `--no-previews` 跳过 pdftoppm 省时，最终交付再生成一次预览。）

### Phase 7b 自动修复循环（1 次请求，最多 2 轮修复 = 3 次构建校验）
```bash
python3 $S/08_repair_loop.py /app/work/deck_spec.json /input/<template.pptx> /app/output/deck.pptx /app/work \
  [--outdir /app/output] [--max-rounds 2] [--max-slides <case.json slide_count>]
```
- 读取 `render_report.violations` 与 `build_log.fit.overflow`，按状态机修改 spec 并重跑 04/05
  （中间轮 05 带 `--no-previews`，最后一轮用 `--pdf` 刷新预览与报告）：
  - **R1-SHRINK**：仅 `body_box_overflow/text_out_of_page/text_in_margin` 且字号高于地板 → 整页
    2pt 降档（不低于 14/12/12）；
  - **R3-SPLIT**：触地板仍违规则按 bullet 中点拆为两页（保序、次页标题加「（续）」、图留前页）；
    若拆页会使总页数超过 `--max-slides`（或 case.json slide_count）→ 不拆，记
    `R-UNRESOLVED reason=max_slides_reached`；
  - **R-UNRESOLVED**：单 bullet 仍溢出、或只剩非版式类违规（text_missing/empty_page/
    image_out_of_page，缩字拆页修不了）→ 如实记录并停止，不静默通过；
  - 若渲染器不可用（render_unavailable）或 04 构建失败 → 停止并如实标注，不伪造结果。
- 读 `/app/work/repair_log.json`（每轮 violations/actions/slide_count_after、converged）与
  `deck_spec.repaired.json`。修复后重跑 09（或 Phase 7c/8）；`status=unresolved` 时在
  result.json 写 `partial` + uncertainty（列明页码与原因）。

### Phase 7c 全册一致性 lint（1 次请求）
```bash
python3 $S/07_consistency_lint.py /app/output/deck.pptx /app/work
```
读 `consistency_report.json`（12 项：inheritance_chain、slide_count_match、title_position、
footer_presence、footer_presence_pagenum、footer_position、font_size_floors、runs_have_ea_latin、
no_empty_placeholders、picture_aspect、contrast、notes_present；标题/结束页豁免页脚、页码与 notes；
contrast 按模板实际背景计算并在 details.background 记录，深色模板用 lt1 浅色文字不会误报）。
有失败项 → 按 failures 修 spec 重建并重跑；不能修的写入 uncertainty，不隐瞒。

### Phase 8 证据映射与收尾（1–2 次请求）
```bash
python3 $S/06_evidence_map.py /app/work/mainline.json /app/work/deck_spec.json \
  /app/work/build_log.json /app/output/render_report.json /app/output/evidence_map.json \
  /app/work/pdf_report.json
```
- 06 的检查：
  - A 每页非封面 claim 有 src；B 文本图号在 mainline.figures 清单中、每个放置的图（含
    `figures[]` 多图）都在标题/图注/bullet 被引用；C 数字在论文全文中存在；
  - **C2 按页定位**：从 src 解析 `p.3` / `pp.2-4` / `第3页`，在 `pdf_report.pages[].text` 的
    对应页文本里核对 claim 引用的数字必须出现在**该页**（不是全文命中即可）；中文页还会计算
    claim 与所引页的文本覆盖率（<0.12 判为 page mismatch）；`src_checks` 汇总核对结果；
  - D notes 齐全；E deviations 记录；F 渲染预览存在。
- 逐条处理 `CHECK:` 报出的 issue（缺 src 的补上并重跑；数字不在论文或不在所引页 → 改数字/改
  src 页码/删，绝不保留假数字；图号双向引用不一致 → 修正；render/consistency 的失败项需先修复再重跑）。
- 若用 `09_finalize.py`：中间件复制与 result.json 已自动完成（旧版手工复制步骤只在手工分步时做）。
- 手工收尾时，把 `/app/work/` 下 mainline.json、deck_spec.json（或 repaired）、build_log.json、
  metrics_report.json、layout_plan.json、consistency_report.json、repair_log.json、env_report.json、
  pdf_report.json、adapt_map.json（如有）复制到 `/app/output/`，并写 CHANGE_LOG.md 与 result.json。
  09 写出的 result.json 在旧 schema 基础上增加：`main_result.slide_count_target/slide_count_ok、
  backend、render_engine、repair_rounds、repair_status、lint_failed、evidence_issues、source_checks、
  artifacts_copied、elapsed_s`，并保留 `output_contract` 全部键在顶层。

手工收尾时 result.json 的最低 schema（09 自动写出的字段更全）：
```json
{
  "case_id": "<来自 case.json>",
  "status": "success|partial|failed",
  "inputs": {"case": "/input/case.json", "paper": "...", "template": "..."},
  "outputs": {"deck_pptx": "/app/output/deck.pptx", "deck_pdf": "/app/output/deck.pdf",
              "previews": "/app/output/pages/", "evidence_map": "/app/output/evidence_map.json",
              "render_report": "/app/output/render_report.json", "build_log": "/app/output/build_log.json",
              "consistency_report": "/app/output/consistency_report.json",
              "mainline": "/app/output/mainline.json"},
  "main_result": {"slides": 12, "template_inheritance": true, "render_consistent": true,
                  "render_violations": 0, "lint_passed": 12, "lint_total": 12,
                  "figures_used": ["Fig. 1"], "deviations": []},
  "uncertainty": ["..."],
  "change_log": ["..."]
}
```
- 若 case.json 含 `output_contract` 字段：把其键名与填好的值原样并入 result.json（与标准字段并列）；
  使用 09 时这一合并由脚本自动完成（`slide_count` 用实测页数）。
- 最后打印 `RESULT_OK <result.json 路径>`（09 打印 `FINALIZE_SUCCESS/PARTIAL/FAILED <路径>`）。

## 4. 版式→角色映射表与多图布局（Phase 5 用；脚本内置同表）

| 角色 | 优先版式名（包含即匹配） | 占位符要求 |
|-|-|-|
| title | "标题幻灯片"/"Title Slide" | title + subtitle |
| agenda | "目录"/"Contents" | title + body |
| section | "节标题"/"Section" | title |
| content | "标题和内容"/"Title and Content" | title + body |
| two_col | "两栏内容"/"Two Content"/"比较" | title + body(+picture) |
| figure | "图片与标题"/"Picture with Caption"/"仅标题" | title + picture |
| closing | "结束"/"Thank"/"致谢" | title(+body) |
| blank | "空白"/"Blank" | 无 |

- 单图：优先版式 picture 占位符实际矩形，否则右栏/下带/全页容器；`fit=contain|cover`。
- 多图（`figures` 列表）：2 图时按区域宽高比选 2×1 或 1×2 堆叠；3–4 图为 2×2 网格；间距
  0.15in，每格底部预留图注条（0.30–0.32in），图注 11pt。
- 构建脚本 `04` 按此表 + 占位符打分（含竖排占位符惩罚）选版式，并在 build_log 记录版式名与原因。

## 5. 异常处置表（按 case 执行，处置必须记录）

1. **模板缺失/解析失败**：pptx_min 兜底构建（标准 16:9 版式、主题字体默认），build_log 记
   `template_unavailable`，result.json 状态 `partial` + uncertainty 说明。
2. **版式缺失**：脚本按占位符打分自动降级（content→title+body→title→blank），记录 deviation。
3. **占位符缺失**：自建同位置文本框/图片容器，deviation 记 `<kind>_placeholder_missing`，
   并删除未使用的残留占位符（lint `no_empty_placeholders` 兜底）。
4. **标题过长**：按 28→24→20 阶梯缩字；20pt 仍超 3 行或盒高 → `title_overflow_unresolved`
   deviation，必须改短标题或拆页（lint 字号地板会拦住 <20pt）。
5. **正文溢出**：planner 2pt 阶梯缩到地板；仍溢出 → `overflow_remains`，交 08 修复循环拆页；
   拆页超 slide_count 上限或最终 unresolved → 不拆/如实标 partial + uncertainty 写明页码。
6. **字体缺失/无 CJK 覆盖**：按字体索引 + fc-match 回退（latin：主题→Calibri/Arial/DejaVu；
   ea：主题→Noto Sans SC/CJK 清单首个），写入 `font_substitutions` 与 result.json.change_log；
   渲染后 pdffonts 可用时再核一次替换。
7. **图表源文件失效/缺失**：图容器位置放灰色占位框 `[图缺失: Fig.X - 来源]`，evidence_map 标
   `status=missing`，uncertainty 说明；禁止找别的图冒充。
8. **扫描版 PDF**：tesseract OCR（eng+chi_sim），OCR 文本单独存 `/app/work/ocr/`，uncertainty
   注明"基于 OCR，可能存在识别误差"。
9. **soffice 缺失/导出失败**：05 如实写 `render_unavailable`/`render_failed` 并退出码 2；
   08 检测到未渲染即停止修复（不伪造收敛）；交付 pptx，status 降为 `partial`，**不伪造预览图**。
10. **预算将尽**（<120 秒或 <8 请求）：跳过目检，立即执行 Phase 8 落盘部分结果，status=partial。

## 6. 提交前自查清单（Phase 8 完成前逐项核对）

- [ ] 页数 = case.json 的 slide_count（若给出）或 result.json 的 slides；09 的 `slide_count_ok=true`；
- [ ] deck.pptx 可打开；每页 slide→layout→master 关系可查；
- [ ] `build_log` 每页 `title_fit.fits=true`（或已按 deviation 处理）；`fit.overflow=false`；
- [ ] 每页文字/数字与论文原文一致（06 检查通过）；**数字出现在 src 所指页**（06 C2/page-level 通过）；
  多图 `figures[]` 全部出现在 evidence_map 且正文/图注引用一致；
- [ ] 图未拉伸（lint `picture_aspect` 通过）；cover 有非零 crop；多图 grid 等尺寸；
- [ ] `render_report.status=rendered`、`page_count_match=true`、`violations=[]`（或逐条已处置）；
- [ ] 逐页 token 覆盖率 ≥0.98；notes 页齐全（title/closing 豁免）；
- [ ] `consistency_report` 12/12 通过，或失败项已写入 uncertainty；
- [ ] 字体替换全部记录在 font_substitutions / change_log；
- [ ] deck.pdf 与 pages/*.png 存在且页数一致；
- [ ] 文字/页脚颜色随模板背景（深底用主题 lt1）且 lint contrast 按实际背景通过；
- [ ] result.json 含 case_id + output_contract 全部字段 + status/uncertainty/change_log；`09_finalize.py`
      运行后的 `finalize_stages.json` 全部 stage ok（或失败原因已写入 uncertainty）；
- [ ] 中间 JSON 已复制到 /app/output（09 自动完成）；CHANGE_LOG.md 可选（change_log 已在 result.json）。

## 7. 最小调用示例与文档

- 完整示例（输入、命令序列、示意输出）见本目录 `EXAMPLE.md`（输出为示意，非正式案例结果）。
- 方法细则（字体度量公式、行高模型、裁切公式、grid、规则号、阈值）见 `METHOD.md`。
- 版本记录见 `CHANGE_LOG.md`；设计定位与验证摘要见 `SUBMISSION.md`、`README.md`。
- 脚本无参数或参数不足时打印 usage；失败打印 `*_FAIL` + 原因，按 §5 处置，不重复同样失败两次。
