# METHOD.md — 方法与规则细则（供复核、复用与维护）

本文件说明 academic-deck-builder 的关键方法与参数，全部规则同时内置于 `scripts/` 各脚本，
SKILL.md 只保留执行摘要。提交版本与说明一致；修改需同步更新 CHANGE_LOG.md。

## 0. deck_spec.json 字段表（04/04b 的输入契约）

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
    "note": "讲稿要点（30–60 词）", "footer": "来源: ..."}]}
```

`role` 必填；`bullets[].src` 必填（title 页除外）；`figure.file` 不存在时 04 自动降级为缺图占位框。

## 1. 模板套用（母版/版式/占位符）

- 用 python-pptx 打开模板：`prs.slide_layouts` 枚举全部版式及占位符（idx/type/位置/提示文本），
  读取主题部分（major/minor 的 latin+ea 字体、dk1/accent1-6 等配色），产出 template_report.json。
- 每个 slide 通过 `prs.slides.add_slide(layout)` 添加 → slide→layout→master 关系真实存在于 OOXML
  （slide XML 的 rels 指向 slideLayout，layout rels 指向 slideMaster），复核者可用
  `python-pptx`/解包 XML 检查；build_log 逐页记录所用版式名与 master。
- 占位符按 kind（title/subtitle/body/picture/footer/slide_number/date）映射；未使用的占位符被删除，
  避免渲染出现"单击此处"提示；页脚与页码优先写入模板 footer/slide_number 占位符。
- 兜底路径（python-pptx 无法安装时）：pptx_min 用标准库直接写最小合法 OOXML（含 master/layout/theme），
  slide→layout 关系仍真实存在，但**不是组织方模板**——此时 inheritance=false、deviation 记录
  `template_unavailable`，状态如实降级。pptx_min 不支持备注，同样如实记录。

## 2. 版式约束（字号/间距阶梯与溢出处理）

默认阶梯（可被 deck_spec.meta 覆盖）：

| 层级 | 默认字号 | 地板 |
|-|-|-|
| 标题 | 28pt | 20pt |
| body level 0 | 18pt | 14pt |
| body level 1 | 16pt | 12pt |
| body level 2 | 14pt | 12pt |
| 页脚/页码 | 9pt | 8pt |

- 溢出估计：`est_height = Σ ceil(Σ字符宽 em / 每行em数) × 字号 × 1.28 + 6pt 段距`；字符宽 em 取
  经验值 CJK=1.0、数字/拉丁≈0.52–0.55、空格与标点=0.30，加粗×1.05。这是**估计值**，最终以
  Phase 7 渲染目检为准（渲染复核为横切要求）。
- 处理顺序：est > 盒高×98% → 整页均匀 2pt 缩字 → 触地板仍溢出 → `overflow_remains` 标记，
  由 Agent 拆页/精简后重建。**任何情况下不越过地板、不裁剪文字、不自动改行数上限**。
- 两栏/图文并排：优先用 two_col 版式；无此版式时 body 占位符收窄至版心 52% 并记录
  `body_ph_resized_to_*_for_figure`；图片按 side 参数放入右/下/全宽容器。
- 页脚（来源定位）与页码全册统一（footer 占位符或左下文本框 9pt #595959；页码右下）。

## 3. 字体与颜色

- 每 run 同时写 `<a:latin typeface>` 与 `<a:ea typeface>`（CJK 与拉丁分开），避免回退错乱。
- 优先主题字体：标题 = major 字体，正文 = minor 字体；主题缺字时按
  latin：Calibri→Arial→DejaVu Sans；ea：Noto Sans CJK SC→思源黑体/文泉驿→字体清单首个 zh。
- 颜色只用主题色：正文 dk1（#1F1F1F）、强调 accent1、页脚灰 #595959；标题不套花哨渐变，
  对比度满足投影/打印可读。
- 每次字体替换都写入 build_log.font_substitutions 与 result.json.change_log，供复核。

## 4. 图表适配

- 等比缩放：`scale = min(bw/iw, bh/ih)`（contain，默认）或 `max(...)`（cover，居中裁切）；
  目标容器优先取版式 picture 占位符实际矩形，否则按角色区域（全宽/右栏/底部）。
- 位图 PNG/JPEG/GIF 与矢量图混排：图片一律按容器适配，不裁剪源文件、不改动源图内容；
  图号沿用论文编号（如 "Fig. 2"），正文 bullet 中的图号引用与 mainline.figures 交叉校验
  （06 脚本 B 检查），图注 caption 与 src 定位随图落页。
- 缺图/坏图：灰色占位框 + `[图缺失: Fig.X - 来源]`，evidence_map 标 missing，不替换、不伪造。

## 5. 批量一致性

- 整册统一走 04 构建脚本：标题位置、页脚、页码、留白、字号阶梯由同一套参数生成；
  逐页结果（版式、字号、适配参数）落入 build_log 供逐页复核。
- 校验：渲染后页数一致（pptx 页数 vs PDF 页数）、逐页 PNG 存在且非空、pdffonts 字体替换检查、
  PDF 文本抽查、逐页目检（封面/图页/结语必检）。

## 6. 证据映射与可核验性

- 输出链条：pdf_report（原文逐页）→ mainline（主线+定位）→ deck_spec（页级设计）→ build_log
  （版式/字号/适配/偏差）→ render_report（渲染与字体）→ evidence_map（逐页 claim+src+图+备注+渲染）。
- 数字一致性：06 脚本把每页引用的数字与论文全文逐 token 比对（去除千分位/空格），不一致即报
  CHECK 让 Agent 修改，保证"页内数字与源材料一致"。
- 复跑：同一 case.json + 同一材料 + 上述脚本序列可重放全部产物；脚本确定性强（无随机参数）。

## 7. deviation 分类（build_log.deviations 取值）

`template_unavailable`、`layout_missing→<name>`、`title_placeholder_missing`、
`body_placeholder_missing`、`picture_placeholder_missing`、`body_ph_resized_to_*`、
`size_shrunk:[...]→[...]`、`overflow_remains`、`figure_missing:<file>`、`font_substituted:<a→b>`、
`template_parse_error`。复核者可按此字典检索全册偏差。

## 8. 已知限制

- 文本溢出估计基于字符宽经验常数，±15% 误差；最终以渲染目检为准（Skill 强制 Phase 7 目检）。
- pptx_min 兜底无备注、无模板继承（仅当 python-pptx 完全不可用时启用）。
- soffice 缺失时无法渲染；交付 pptx + 如实标注，不伪造预览。
- 版式选择基于名称模式 + 占位符打分，对非标准命名的模板可能选中近似版式；deviations 已记录，
  可人工换 `spec.layout` 显式指定。
