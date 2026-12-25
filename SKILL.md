---
name: academic-deck-builder
description: >-
  Turn a paper PDF, figures, and an optional existing deck into an editable
  academic PowerPoint on the GIVEN template: real master/layout inheritance,
  measured font metrics, aspect-preserving figures, native tables, rendered
  PDF checks, bounded repair, page-level evidence mapping and a one-command
  finalizer. Use when the task asks to build or adapt a template-constrained
  academic/research presentation (paper -> PPT, 组会/答辩/汇报) with editable
  output and source traceability.
---

# Academic Deck Builder v5

把研究材料（论文 PDF、图、可选旧 deck）变成**真正套用指定模板**的可编辑学术 PPT，并交付渲染件、
`result.json` 与逐页证据映射。主路径只有一条：先写 `deck_spec.json`，再运行 `09_finalize.py`。
分步调试细节见 `references/STEPWISE.md`；公式/规则/阈值见 `METHOD.md`。

## 1. 输入输出契约

- 输入：`/input/case.json`（`paper`、`template`、`figures_dir`、`slide_count`、`output_contract` 等），
  模板 `/input/*.pptx`，论文 `/input/*.pdf`；工作目录 `/app/work`，输出目录 `/app/output`。
- 必交输出：`/app/output/result.json`（顶层包含 case_id、`output_contract` 全部字段、`status`、
  `slide_count`、`main_result`、`uncertainty`、`change_log`），以及 `deck.pptx`、`deck.pdf`、
  `pages/` 预览、`evidence_map.json`、`build_log.json`、`render_report.json`、`finalize_stages.json`。
  `09_finalize.py` 会复制产物并写 `result.json`（一键收尾，不要手工拼 result）。
- `status=success` 需同时满足：页数符合 contract、模板继承保留、lint 全过、渲染 0 violations、
  evidence 0 issues、修复收敛。否则为 `partial/failed`，原因必须写入 `uncertainty`。

## 2. 硬性规则（违反即失败）

1. **必须套用给定模板**：构建走 python-pptx 的 layout/placeholder 继承；禁止用默认模板或
   `pptx_min` 冒充模板继承。只有 python-pptx 完全不可用时才允许 `pptx_min`，且 `build_log`
   的 `inheritance=false`、`deviations` 与 `uncertainty` 必须如实记录。
2. **页数硬上限**：最终页数不得超过 `case.json` 的 `slide_count`（也传给 08 作为 `--max-slides`）。
3. **不编造**：提纲/数字/图表/引用必须来自论文或输入材料；每条 non-cover claim 必须带 `src`
   （如 `p.3`、`pp.3-4`、`p.4 Table 2`）；数字要能在原文/引用页找到。无法核对时写 `uncertainty`。
4. **只改 `deck_spec.json` 与 `mainline.json`**，不手改 `deck.pptx`、不修改 `scripts/`、不伪造预览或报告。
5. **讲稿与来源**：内容页/结尾页必须有 `note`（30–60 词讲稿要点）；字体/颜色/对比度/图片比例由脚本处理。
6. 每张图片必须被正文或图题引用（`Fig. N` / `图 N`），引用与 `figures[]`/`figure.ref` 对应。

## 3. 最短执行路径（默认只用这条）

设 `$S` 为 Skill 的 `scripts/` 目录（例如 `/skills/weekly-skill/scripts`）。

### Step 1 盘点（1–2 次请求）

```bash
python3 $S/01_env_probe.py /app/work
python3 $S/02_pdf_inventory.py /input/<paper>.pdf /app/work
python3 $S/03_template_inspect.py /input/<template>.pptx /app/work
```

读 `env_report.json`、`pdf_report.json`（逐页文本 + 图表清单/已保存图片）、`template_report.json`
（版式名、占位符、主题字体/颜色）。若论文是扫描件/无文本层，记录 `uncertainty`，只用可读图表并在
notes 说明；若模板缺版式，按角色回退并记录 deviation。

### Step 2 主线与页面设计（1 次请求）

通读论文，写 `/app/work/mainline.json`（问题、方法、主要结果/数字、图表、限制）与
`/app/work/deck_spec.json`。最小 schema：

```json
{"meta": {"slide_count_target": 8, "font_ea": null, "font_latin": null},
 "slides": [
  {"id": 1, "role": "title", "title": "题目", "subtitle": "作者/单位/年份", "note": "开场"},
  {"id": 2, "role": "content", "title": "方法要点", "title_src": "p.2 §3",
   "bullets": [{"text": "关键句（含数字 92.7）", "level": 0, "src": "p.4 Table 2"}],
   "note": "30-60 词讲稿"},
  {"id": 3, "role": "figure", "title": "主要结果", "title_src": "p.4",
   "bullets": [], "figure": {"file": "/app/work/figures/fig-p04-I1-xxxx.png", "ref": "Fig. 1",
     "caption": "Fig. 1 ...", "src": "p.4", "fit": "contain", "side": "full"},
   "note": "30-60 词"},
  {"id": 4, "role": "content", "title": "结果对比", "title_src": "p.4 Table 2",
   "table": {"headers": ["Method", "F1"], "rows": [["Baseline", "89.5"], ["Ours", "92.7"]],
             "src": "p.4 Table 2", "col_widths": [2.0, 1.0]},
   "note": "30-60 词"}
 ]}
```

要点：
- `role` ∈ title/agenda/section/content/two_col/figure/closing/blank；`layout=null` 自动选版式。
- `figure` 单图，`figures` 多图列表；`fit`：`contain`（完整）/`cover`（裁切填满，不拉伸）。
- `table`（原生可编辑表格）只放在**无图**页；`headers`+`rows`+`src` 必填。`headers` 可为二维数组
  表示多行表头，`merges:[{r1,c1,r2,c2}]`（0 基）合并单元格，`align` 为 `l/c/r` 或逐列列表；
  超过 ~8 行建议拆页/换图，避免字号低于 8pt。表格数字会与论文/引用页核对；不要与
  `figure`/`figures` 同页混用（会被跳过并记 deviation）。
- 引用定位优先写页码（`p.N`/`pp.M-N`/`第N页`），可附 `Table 2`/`§3.1`；数字必须出现在所引页。
- 图片文件优先用 `pdf_report.figures[].file` 或 `case.figures_dir` 内文件；若 02 产生
  `source="page_crop"`（按 Fig./图题注裁切，`needs_review=true`），先核对裁切边界再使用；
  无合适图则不要硬塞图。
- 讲稿 `note` 必须写；别把整篇论文贴进 bullet（每条 ≤ ~60 字，超出用拆页/多条）。

### Step 3 一键收尾（1 次请求）

```bash
python3 $S/09_finalize.py /input/case.json /app/work/deck_spec.json \
  /input/<template>.pptx /app/output /app/work
```

它依次执行：字体度量 → 版式计划 → 08 修复循环（04+05，最多 2 轮）→ 05 终检与预览 →
07 一致性 lint → 06 证据映射 → 复制产物 → 写 `result.json`。正常输出
`FINALIZE_SUCCESS /app/output/result.json`。

**若输出 `PARTIAL/FAILED`**：读 `/app/output/result.json` 的 `uncertainty`/`main_result`、
`/app/output/evidence_map.json` 的 `checks.issues` 与 `finalize_stages.json`，只改
`deck_spec.json`/`mainline.json` 的对应字段，然后**重跑 09**（最多 2 次）：
- lint 失败（notes/footer/contrast/figure ref/aspect）→ 补 `note`/`src`/`footer`，修正 ref/caption；
- evidence issue（数字不在原文/引用页、图未引用、缺来源）→ 改 `src` 或删改不实数字/claim；
- 页数不符 → 调整 `slides` 数量或合并/精简 bullet，使页数 ≤ `slide_count`；
- 渲染 violations/overflow → 先让 08 自动修（缩字→紧凑→拆页）；仍 unresolved 时删减/缩短该页
  bullet 或减少图片，再重跑 09；
- 无法修复的客观限制（无渲染器/无 python-pptx/模板异常）→ 保留诚实的 partial 与 `uncertainty`，
  不要伪造 success。

### Step 4 交付自查（无需额外请求）

- `/app/output/result.json` 存在，顶层含 `output_contract` 所有字段，`status` 与 uncertainty 一致；
- `slide_count` 等于实际 PPT 页数且 ≤ case 目标；`build_log.inheritance=true`（除非已记录降级）；
- lint pass_rate=1.0、render violations=0、evidence issues=0（warnings 可保留并在 uncertainty 说明）；
- `deck.pptx`、`deck.pdf`、`pages/page_*.png`、`evidence_map.json` 均存在；
- 打印 `RESULT_OK /app/output/result.json` 作为最终交付信号。

## 4. 常见异常速查

| 现象 | 处置 |
|---|---|
| `render_unavailable` / 无 soffice 或 PDF 工具 | 不伪造预览；保留 `deck.pptx` 与 uncertainty，按 partial 交付 |
| 无 python-pptx → `backend=pptx_min` | 继承标记 false，deviations 记录；可交付但需说明无模板继承；表格退化为文本 |
| `max_slides_reached` | 08 先 R1 缩字、R2 紧凑（11/10/10pt），仍溢出且无页可拆时标 unresolved；手工精简该页 bullet/图后重跑 |
| 字体缺失/CJK 覆盖不足 | 脚本回退并写 `font_substitutions`；不手工指定奇怪字体名 |
| 背景深色/渐变/图片或版式级覆盖 | 04/07 解析母版、版式与主题背景（渐变取均值与色标、图片取均值与 p10/p90）自动选 dk1/lt1；保存后回填模板背景，仍以 07 lint 实测为准 |
| 论文页文本不全/扫描 | 02 会标 low_text_pages；06 把不可靠页的页级差异降为 warnings；在 uncertainty 说明 |
| 模板版式名不标准 | 自动按角色回退并记 deviation；不要因此改用默认模板 |

## 5. 文档索引

- `METHOD.md`：模板继承、度量模型、规则号（R-TITLE/R-BODY/R1/R2/R3）、schemas、阈值与限制。
- `references/STEPWISE.md`：v3 详细分步调试/手工修复/旧版流程（默认不需要读）。
- `references/CALIBRATION.md`：真实 LibreOffice 行高校准数据与残余风险；`AGENT_BENCHMARK.md`：
  base-Agent 配对评测协议与预注册评分规则。
- `EXAMPLE.md`：最小输入/调用/示意输出（非正式案例）。`SUBMISSION.md`/`BENCHMARK.md`/`CHANGE_LOG.md`：
  作品说明、本地对照与版本记录。
