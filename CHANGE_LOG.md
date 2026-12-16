# CHANGE_LOG.md — 版本记录

## v2.0.0（度量版式 + 渲染实测闭环；本地验证完成，待提交）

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
