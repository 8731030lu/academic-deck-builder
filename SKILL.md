---
name: academic-deck-builder
description: >-
  Turn research material (paper PDF, figures, optionally an existing starting
  deck) into an editable academic PowerPoint presentation on a GIVEN template,
  with real master/layout/placeholder inheritance, page-level claims and source
  locators, speaker notes, aspect-preserving figure placement, and rendered
  PDF/PNG verification. Use whenever the task asks to organize a paper or
  research material into template-conformant slides ("学术 PPT 模板与格式适配",
  slide deck from paper, adapt an old deck onto a new template, layout/format
  adaptation of academic presentations).
---

# Academic Deck Builder：论文/材料 → 模板化可编辑学术 PPT（证据映射 + 渲染复核）

本 Skill 把「论文或研究材料」组织成结构清楚、证据可追溯、可编辑、真正套用指定模板的学术汇报
PPTX，并交付渲染件与逐页证据映射。它不追求"多"，只保证三件事：**模板真套用**（母版→版式→
占位符继承可查）、**内容与源材料对得上**（文字/数字/图号逐页可核）、**结果可复跑**（日志 +
导出件齐全）。

## 1. 硬性规则（任何阶段违反即视为失败）

1. **只认真实文件**：一切事实、数字、图表号只从 `/input` 下的实际文件复制；文件里没有的内容
   一律不写。不允许按文件名或领域标签猜内容。
2. **每页一个主张**：正文 bullet 每条 ≤ 25 词，每条必带 `src`（来源定位：页码/章节/图表号，
   如 `p.3 §2.2 Fig. 1`）。数字原样引用，不改写。
3. **模板优先**：内容写入模板版式的真实占位符；占位符缺失才自建文本框，并把原因写进
   build_log 的 deviations。禁止"把整段论文粘进默认文本框"。
4. **字号下限**：正文 ≥12pt、标题 ≥18pt（构建脚本内置 20/14/12/12 地板）。溢出时先按阶梯缩字，
   触底仍溢出必须**拆页或删 bullet**，绝不无限压字、绝不静默裁剪。
5. **图片只等比**：contain/cover 缩放，禁止自由拉伸；图号沿用论文原图号，正文引用与图注一致。
6. **字体**：中英文字体分开指定（latin + ea 双 runs），优先主题字体；主题字体缺失时按
   env_report 的 font-discovery 结果回退，并记入日志。
7. **渲染必须复核**：pptx → PDF → 逐页 PNG；页数、内容、字体替换、图片丢失全部记入
   render_report；发现问题回改重跑。
8. **中间产物随时落盘**（/app/work），最终产物只放 /app/output；失败也交部分结果并如实标注。
9. **时间纪律**：900 秒 / 64 次模型请求。脚本承担全部机械工作，模型只做：读文件、写
   mainline.json、写 deck_spec.json、目检 PNG、写 result.json。每阶段一次脚本调用即可。
10. **诚实**：状态只写 success/partial/failed；不确定性、缺失材料、运行失败分别说明；禁止伪造
    分数、软件状态或科学数据。

## 2. 运行时契约

- 输入：`/input/case.json`、`/input/task.md` 及材料（论文 PDF、模板 PPTX、图目录、可能存在的旧
  deck）。`case.json` 若含硬约束（`slide_count`/`audience`/`duration_min`/`template`/`paper`/
  `figures`/`existing_deck` 等键）必须遵守；若含 `output_contract`/`expected` 字段，result.json
  必须原样包含其全部键名并填值。
- 工作目录：`/app/work`（中间产物）。输出目录：`/app/output`（最终产物）。
- 本 Skill 脚本目录：`S=`/skills/weekly-skill/scripts`。以下命令统一用
  `python3 $S/0X_xxx.py`（Windows 环境用 `python`）。
- 三案例三重复：Skill 必须可重复运行、结果确定；脚本均有确定性输出。

## 3. 执行流程（按顺序，每阶段后检查输出）

### Phase 0 环境探测（1 次请求）
```bash
python3 $S/01_env_probe.py /app/work
```
读 `/app/work/env_report.json`：确认 `pptx` 模块、`soffice`、`pdftotext`、`pdftoppm`、字体。
若无 `pptx` 模块，先执行一次 `python3 -m pip install --quiet python-pptx`（脚本已内置该逻辑并缓存
结果）；仍不可用则全程走 pptx_min 兜底（见 §5-8）。

### Phase 1 输入解析（1–2 次请求）
读 `/input/case.json` 与 `/input/task.md`；列出 `/input` 全部文件（含子目录）。提取：
- 硬约束：目标页数、听众、时长、模板路径、论文路径、图目录、旧 deck 路径（若存在则走 Phase 5b 适配模式）。
- `output_contract` 字段（记下键名，Phase 8 必须填回）。
- 若 `/input/case.json` 缺失：状态记 `partial`，凭 task.md 继续。

### Phase 2 论文盘点（1 次请求 + 通读）
```bash
python3 $S/02_pdf_inventory.py /input/<paper.pdf> /app/work
```
- 读 `/app/work/pdf_report.json`：页码、每页文本预览、figure 清单（页/bbox）、`low_text_pages`。
- 若全文 <300 字符（扫描件）：对 `/app/work/pages/` 预览图逐页 OCR（`tesseract <png> <out> -l eng+chi_sim`，
  按需装 `tesseract-ocr-chi-sim`），OCR 文本存 `/app/work/ocr/`。
- 通读全文（分批 read，必要时按页读取文本），记录：研究问题、方法、关键结果（数字）、局限性、
  全部图表号及其页码定位。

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
读 `/app/work/template_report.json`（+ 人类可读 `template_report.txt`）：版式清单、占位符类型/位置、
主题字体、主题色。模板缺失或解析失败时按 §5-1 处置。

### Phase 5 页面设计 → `/app/work/deck_spec.json`（1–2 次请求）
设计规则：
- 页数与时长遵守 case 约束；无约束默认 10±2 页。结构：封面→背景与问题→方法→结果（每页一个主要
  结果，图随结果）→限制→结论/致谢。
- 每页 ≤5 bullets；标题 = 本页主张；`figure` 块给 `file/ref/caption/src/fit/side`；
  `note` 写 30–60 词讲稿要点；`footer` 写"来源: p.X §Y"。
- 中文内容 ea 用主题 ea 字体（缺失→Noto Sans CJK SC），英文 latin 用主题 latin（缺失→Calibri/DejaVu）。
- deck_spec.json 结构（完整 schema 见 METHOD.md，必填字段：id/role/title/bullets[].text+src）：
```json
{"meta": {"audience": "", "duration_min": null, "author": "", "date": ""},
 "slides": [
   {"id": 1, "role": "title|agenda|section|content|two_col|figure|closing|blank",
    "layout": null, "title": "", "title_src": "",
    "bullets": [{"text": "", "level": 0, "src": "p.3 §2.2", "bold": false}],
    "figure": {"file": "/input/figs/fig1.png", "ref": "Fig. 1", "caption": "", "src": "p.4",
               "fit": "contain", "side": "right|left|bottom|full"},
    "note": "", "footer": ""}
 ]}
```
- **旧 deck 适配模式**（case 提供 existing_deck 时）：
```bash
python3 $S/04b_deck_adapt.py /input/<existing.pptx> /app/work
```
读生成的 `/app/work/deck_spec.json` 骨架与 `/app/work/adapt_map.json`，把每条 bullet 的 `src` 按论文
补齐（图与正文引用对齐），修正 role，再进入 Phase 6。适配原则：原 deck 的文字/数字/图片**原样搬运**，
只改版式映射；搬运记录由 adapt_map.json 保存。

### Phase 6 构建（每次 1 请求，最多循环 3 轮）
```bash
python3 $S/04_deck_build.py /app/work/deck_spec.json /input/<template.pptx> /app/output/deck.pptx /app/work
```
读 `/app/work/build_log.json`：
- `deviations` 非空 → 逐条评估是否可接受（占位符缺失→自建文本框属可接受，但要记因）；
- `fit.overflow=true` 的页 → **拆成两页或删 bullet**（不缩到地板以下），改 spec 重建；
- 全部通过后把 deck_spec.json 与 spec_resolved.json 一并留存。

### Phase 7 渲染复核（1 次请求 + 目检 1–2 次）
```bash
python3 $S/05_render_check.py /app/output/deck.pptx /app/output
```
读 `/app/output/render_report.json`。然后用 read_image 目检 `/app/output/pages/` 的 PNG：封面、每个
图页、结语必看；页数 ≤12 时全看。检查：文字溢出/越界、图片变形、字体缺字（豆腐块）、空白页、
图注与正文引用错位。发现问题→改 spec→重跑 Phase 6–7（循环计入预算）。字体替换按 §5-6 处置。

### Phase 8 证据映射与收尾（1–2 次请求）
```bash
python3 $S/06_evidence_map.py /app/work/mainline.json /app/work/deck_spec.json \
  /app/work/build_log.json /app/output/render_report.json /app/output/evidence_map.json \
  /app/work/pdf_report.json
```
- 逐条处理 `CHECK:` 报出的 issue（缺 src 的补上并重跑；数字不在论文中的 → 改写或删，绝不保留假数字）。
- 把 `/app/work/` 下的 mainline.json、deck_spec.json、build_log.json、spec_resolved.json、env_report.json、
  pdf_report.json、adapt_map.json（如有）复制到 `/app/output/`。
- 写 `/app/output/CHANGE_LOG.md`（本次运行的全部修改记录：拆页、缩字、字体替换、缺图处置）。
- 写 `/app/output/result.json`，schema：
```json
{
  "case_id": "<来自 case.json>",
  "status": "success|partial|failed",
  "inputs": {"case": "/input/case.json", "paper": "...", "template": "..."},
  "outputs": {"deck_pptx": "/app/output/deck.pptx", "deck_pdf": "/app/output/deck.pdf",
              "previews": "/app/output/pages/", "evidence_map": "/app/output/evidence_map.json",
              "render_report": "/app/output/render_report.json", "build_log": "/app/output/build_log.json",
              "mainline": "/app/output/mainline.json"},
  "main_result": {"slides": 12, "template_inheritance": true, "render_consistent": true,
                  "figures_used": ["Fig. 1"], "deviations": []},
  "uncertainty": ["..."],
  "change_log": ["..."]
}
```
- 若 case.json 含 `output_contract` 字段：把其键名与填好的值原样并入 result.json（与上面的标准字段并列）。
- 最后打印 `RESULT_OK <result.json 路径>`。

## 4. 版式→角色映射表（Phase 5 用；脚本也内置同表）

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

构建脚本 `04` 会自动按此表 + 占位符打分选取版式，并在 build_log 记录选中的版式名与选取原因
（显式/模式/评分），供复核。

## 5. 异常处置表（按 case 执行，处置必须记录）

1. **模板缺失/解析失败**：pptx_min 兜底构建（标准 16:9 版式、主题字体默认），build_log 记
   `template_unavailable`，result.json 状态 `partial` + uncertainty 说明。
2. **版式缺失**（无对应角色版式）：脚本按占位符打分自动降级（content→title+body→title→blank），
   deviation 记 `layout_missing→<chosen>`。
3. **占位符缺失**（版式无 title/body/picture 占位符）：自建同位置文本框/图片容器，deviation 记
   `<kind>_placeholder_missing`，并把未使用的残留占位符删除以免渲染出"单击此处"提示。
4. **文本框溢出**：脚本按 2pt 阶梯缩字到地板（正文 14/12/12、标题 20）；仍溢出 → `overflow_remains`
   标记，必须拆页/精简后重建；严禁越过地板。
5. **字体缺失**：对照 env_report 字体清单：主题 latin 缺失 → Calibri→Arial→DejaVu Sans 依序；
   主题 ea 缺失 → Noto Sans CJK SC→文泉驿/思源黑体→任一 zh 字体；替换记入 build_log 与 result.json。
6. **图表源文件失效/缺失**：该图容器位置放灰色占位框 `[图缺失: Fig.X - 来源]`，evidence_map 标
   `status=missing`，result.json 的 uncertainty 说明；禁止找别的图冒充。
7. **扫描版 PDF**：tesseract OCR（eng+chi_sim），OCR 文本单独存 /app/work/ocr/，主文本仍以原文为准，
   uncertainty 注明"基于 OCR，可能存在识别误差"。
8. **soffice 缺失/导出失败**：重试一次（`--norestore`）；仍失败 → 交付 pptx + render_report 如实标注
   `render_unavailable`，status 降为 `partial`，**不得伪造预览图**。
9. **case.json 缺失 output_contract**：result.json 仍含 §3 的标准字段；无字段可编造。
10. **预算将尽**（<120 秒或 <8 请求）：跳过目检，立即执行 Phase 8 落盘部分结果，status=partial。

## 6. 提交前自查清单（Phase 8 完成前逐项核对）

- [ ] deck.pptx 可打开；页数 = result.json 的 slides；每页 slide→layout→master 关系在 build_log 可查；
- [ ] 每页文字/数字与论文原文一致（06 脚本 C 检查通过）；
- [ ] 图号与正文引用一致，图未拉伸（build_log figure.placed.scale 只乘一个系数）；
- [ ] 全册页脚/页码/标题位置一致；字体替换全部记录；
- [ ] deck.pdf 与 pages/*.png 存在且页数一致（render_report page_count_match=true）；
- [ ] 封面→结论主要页类型齐全（coverage 六类要素为真）；
- [ ] result.json 含 case_id + output_contract 全部字段 + status/uncertainty/change_log；
- [ ] 所有中间 JSON 已复制到 /app/output；CHANGE_LOG.md 已写。

## 7. 最小调用示例与文档

- 完整示例（输入、命令序列、示意输出）见本目录 `EXAMPLE.md`（其中输出为示意，非正式案例结果）。
- 方法细则（版式映射、字号阶梯、等比缩放公式、deviation 分类）见 `METHOD.md`。
- 版本记录见 `CHANGE_LOG.md`。
- 脚本参数错误时用 `python3 $S/<script>.py` 无参数运行查看 usage 提示；脚本失败一律打印
  `*_FAIL` + 原因，按 §5 处置，不重复同样失败两次。
