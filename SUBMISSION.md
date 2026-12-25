# SUBMISSION.md — 学术 PPT 模板与格式适配 Skill（academic-deck-builder v5.0）

## 好任务：解决什么真实问题，为什么值得做

科研汇报的核心动作是"把论文变成 PPT"，而现有 Agent 或工具普遍止步于"看起来像一份 PPT"：
论文整段粘进默认模板、母版与版式从未被继承、文本框溢出后把字号压到不可读、图表拉伸变形、
图号与正文引用错位、只有封面和前三页换了模板、导出 PDF 后字体被替换或图片丢失。这类产物
无法进入真实科研流程，返工与人工核对成本极高。

本作品把该任务定义为**可验证的工程问题**，只承诺三件可复核的事：指定模板被真实套用
（母版→版式→占位符继承关系可查）；页内文字、数字、图号与源论文一致（逐页证据映射）；
**整册版式与导出结果可被实测、修复与复跑**（真实字体度量 → 构建 → PDF bbox/token 实测 →
有界修复循环 → 全册一致性 lint，全部落盘）。值得做，是因为它把"学术 PPT"从主观排版作业
变成可检查、可复用、可度量的工程流程。

## 好作品：Skill 怎么用，关键流程、输入输出与适用条件

**适用条件**：给定研究材料（论文 PDF、图表、可选旧 deck）与一个带母版/版式的 PPT 模板；
语言中英均可；目标听众与时长/页数可在 case.json 给定。

**关键流程**（15 个 Python 文件：10 个编号阶段脚本 + 2 个度量/规划脚本 + 3 个共享模块；重活全部在脚本内，Agent 只写两份 JSON + 读报告决策）：
1. 环境探测（01）：python-pptx/PIL/pypdf/fitz、soffice/pdftotext/pdftoppm/pdffonts/fc-match、字体清单；
2. 论文盘点（02）：逐页文本（含单页全文 `text`）+ 图表清单（页/bbox）+ 页 PNG 预览；
3. 主线提取：Agent 写 `mainline.json`（问题/方法/结果/局限，每条带页码定位）；
4. 模板盘点（03）：版式/占位符/主题字体/主题色清单；
5. 页面设计：Agent 写 `deck_spec.json`（页级主张、`figure`/`figures[]` 图引用、讲稿备注、来源页脚）；
   旧 deck 适配走 04b（内容原样搬运→版式重映射）；页数遵守 case.json 的 slide_count 硬上限；
6. **真实字体度量与版式计划**（`layout_metrics.py` + `layout_planner.py`）：字体文件索引 + fc-match
   定位，Pillow/FreeType 实测 advance width 计算换行与块高；标题 28→24→20pt 阶梯、正文
   [18,16,14]→地板 [14,12,12] 规则化缩字，带规则号与预测值；
7. 构建（04）：真实版式添加、占位符填充、标题/正文按实测缩字、**cover 真裁切**（crop_left/right/
   top/bottom）、多图 1×2 / 2×2 grid、中英双字体 run、页脚/页码统一；**文字/页脚颜色跟随模板
   母版/版式背景**（浅底用主题 dk1、深底用 lt1，支持渐变 stops 与图片均值/p10/p90 最坏对比度），
   accent1 保留记录；**原生表格支持多行表头、合并单元格、对齐与自动字号/行高估算**；保存回填
   python-pptx 会丢失的 gradient/image 模板背景；`build_log.json` schema 2.0 记录 `title_fit`/`fit`
   （含 `box_xywh_in`）/`figures[]`/`table`/`colors`/`background`/`font_substitutions`/`deviations`；
8. **渲染实测**（05）：soffice（或 `--pdf`/`RENDER_HOOK`）→ PDF → 逐页 PNG；`pdftotext -bbox`
   提取文本 bbox 检测越界/安全区；逐页 token 覆盖率（≥0.98）；`body_box_overflow` 检测正文墨迹
   超出版心占位符框；图片 bbox（PyMuPDF 可用时）；notes 回读；预测-实测高度偏差；`violations[]`；
   `--no-previews` 供修复中间轮省时；soffice 使用独立 profile 避免锁冲突；
9. **自动修复循环**（08）：读 `violations[]` + `fit.overflow`，按状态机 R1 缩字（未触底）→
   R3 拆页（触底，保序、次页标题加「（续）」），最多 2 轮（共 3 次构建+渲染），输出
   `repair_log.json`；只有 overflow/margin 类触发缩字拆页，text_missing 等非版式违规不误修；
   **拆页受 `--max-slides`（case.json slide_count）硬约束**，超限记 `max_slides_reached` 并标
   unresolved；不可修复或渲染不可用时如实标 `unresolved`/`render_unavailable`/`build_failed`；
10. **全册一致性 lint**（07）：12 项检查（继承链、页数一致、标题位置、页脚/页码存在与位置、
    字号地板、run 的 latin+ea、空占位符、图片比例、WCAG 对比度**按逐页实际背景**、notes），
    报告 `consistency_report.json`；
11. 证据映射（06）：逐页 claim+src+`figures[]` 多图+备注+渲染覆盖率，图号双向一致、数字与论文
    全文交叉比对；**C2 页级定位**：解析 src 的 `p.N`/`pp.M-N`/`第N页`，核对引用的数字必须出现
    在所引页文本（中文页另算 claim 文本覆盖率），`src_checks` 汇总核对结果；并入 render
    violations 与 lint failures；多行表头表格展平做数字证据；
12. **一键收尾**（09_finalize.py）：一次调用编排 度量→规划→08 修复→05 终检→07 lint→06 证据映射，
    把中间件复制到 /app/output，并生成 result.json（case_id + output_contract 全部字段 +
    slide_count 校验 + status/uncertainty/change_log + 各阶段耗时 `finalize_stages.json`）。

**输入**：/input/case.json、/input/task.md、论文 PDF、模板 PPTX、图目录、（可选）旧 deck。
**输出**：/app/output/deck.pptx（可编辑）、deck.pdf、逐页 PNG、evidence_map.json、
render_report.json、build_log.json、consistency_report.json、repair_log.json（如有修复）、
metrics_report.json、layout_plan.json、mainline.json、deck_spec.json、result.json、
finalize_stages.json、CHANGE_LOG.md。

**异常处理**：模板缺失→标准版式兜底并降级标注；版式/占位符缺失→打分降级+自建容器+删除残留
占位符；标题过长→阶梯缩字并记录；正文溢出→缩字至地板后由 08 拆页（不超 slide_count 上限）；
字体缺失/无 CJK 覆盖→按字体索引+fc-match 回退并写入 `font_substitutions`；缺图→占位框+missing
标记；无渲染器→`render_unavailable` 且不伪造预览；修复未收敛或页数超限→partial + uncertainty
列明页码与原因。

**可复用资源**：`scripts/` 15 个 Python 文件（python 标准库 + python-pptx/Pillow/pypdf 可选增强，
缺失时自动降级并记录）、`METHOD.md` 规则与公式、`EXAMPLE.md` 调用示例、`SKILL.md` 执行流程、
`BENCHMARK.md` 本地增益对照、`AGENT_BENCHMARK.md` 配对评测协议与预注册 rubric、
`references/CALIBRATION.md` 真实 LibreOffice 校准数据。全部为文本资源，无二进制、单文件 <500KB、总量 <2MB。

## 好效果：对比与增益（本地合成基准，非官方结果）

同一 7 页组合案例（长标题 + 16:9 宽图 cover + 四图网格 + 3 条超长 bullet），同一模板、同一
PowerPoint COM 渲染夹具、同一 v2 实测器（`BENCHMARK.md`，`bohrium/local-test/bench/`）：

| 指标 | B0 朴素基线 | B1 v1 Skill | B2 v2 Skill |
|-|-|-|-|
| 页面尺寸/模板继承 | 4:3 默认模板（不达标） | 16:9，真实版式 | 16:9，真实版式 |
| 图片数（含四图网格） | 2 | 1（多图丢失） | 5 |
| 图片拉伸失真 | 2 | 0 | 0 |
| cover 真裁切图片 | 0 | 0 | 2 |
| 标题溢出页 | 1 | 1 | 0 |
| 渲染 violations | 3（出页/文本缺失） | 0（但日志 overflow=true，文本底 540.6pt 触页边） | 0（修复后） |
| 最低 token 覆盖率 | 0.569 | 0.981 | 1.000 |
| 全册 lint 通过 | 6/12 | 11/12（空占位符残留） | 12/12 |
| 自动修复轮次 | 0 | 0 | 2（3 轮构建校验，最终 9 页） |
| 全流程脚本+渲染耗时 | ~11.6s | ~12.7s | 53.6s（含 3 次渲染） |

- 相对 v1（平台得分 69.67/100，outcome=partial）：v2 补齐了 v1 的 6 个代码级缺口——真实字体
  度量（G1）、标题适配（G2）、cover 真裁切与多图网格（G3）、env_report 字体回退接通（G4）、
  PDF bbox/token 实测（G5）、全册 lint 与对比度（G6）；主案例预测-实测行跨度误差 0.1%。
- 效率：脚本化阶段单次运行即可给出可执行决策清单（缩字页、溢出页、越界页、字体替换、lint
  失败项）；SKILL 自约束单案例模型请求 ≤12 次（本地脚本化基准不调用模型，未实测 LLM 请求数，
  仅实测脚本耗时）。
- 可靠性：确定性输出、幂等可复跑（同路径重复构建 deck.pptx 与 build_log.json 字节一致；
  zip 时间戳已归一化）；无 soffice 时诚实降级（exit 2 + render_unavailable）；
  修复最多 2 轮，未收敛保留产物并标 partial，绝不静默通过。
- 相对 v2（平台得分 72.0/100，outcome=partial）：v3 补齐三项 P0 工程闭环——① `09_finalize.py`
  一键收尾与 result.json 契约/页数校验；② 06 的按页定位证据核对与 `figures[]` 多图映射；
  ③ 08 的 slide_count 硬上限 + 违规类型分流 + 中间轮跳过预览；另加模板背景感知的文字颜色
  （深浅底自动选 dk1/lt1）与按实际背景的对比度 lint。主案例 8 页经 09 一键收尾 status=success，
  28 条 claim 全部完成页级核对、numbers_missing=0；v3 测试 A7–A26 19/19 通过（含无 PyMuPDF 的
  pypdf 图抽取回退与 CJK 字宽探针）；仓库附 `tests/`（自举回归 + B0 vs Skill 基准）、
  `requirements.txt` 与 MIT `LICENSE`。
- 平台官方评分：v1 69.67/100（partial）、v2 72.0/100（partial）、v3 71.0/100（partial，
  attempt 172242，2026-12-25 final）。
- v4（本地验证，未提交平台/未推送）：SKILL 入口 25.2KB → 8.9KB，默认单路径（盘点→spec→09→修 spec重跑）；
  FIT_RATIO 0.92 留渲染余量；max-slides 下新增 R2 紧凑 11/10/10pt；06 页码变体与不可靠页
  warning 降级（result 增 evidence_warnings）；新增原生可编辑表格（表头 accent、表格 claim 页级核对）；
  04b 保留 subtitle 与多图 figures[]；v4 测试 A7–A29 22/22，主案例 09 仍 success。
- v5（本地验证，已推送 GitHub，未提交平台）：在 v4 基础上完成五项边界补强——① 真实 Windows LibreOffice
  26.8.4.1 校准：14/18/20/24pt 行距因子均 1.20×字号，4 行跨度预测 0.90in=实测 0.90in，段落 pitch
  模型 31.92pt vs 实测 31.2pt（偏保守），0 violations，A30 用真实 soffice 校验；② base-Agent
  对照协议与 `compare_agents.py`（85 分自动 + 15 分盲评，≥3 次重复 median/IQR；仅合成自测通过，
  真实 base 未运行）；③ 矢量/扫描页按题注裁切 `page_crop`（整页图排除、needs_review）A31；④
  渐变/图片/版式级背景解析与保存回填 A32；⑤ 原生多行表头/合并单元格表格 A33；⑥ 图片占位符
  清理 A34。v5 全套 A7–A34 **27/27 通过**，Agent 从零试跑 mock 8/8 与矢量+渐变 5/5 均
  `FINALIZE_SUCCESS`（lint 12/12、0 violations、0 evidence issues）。
- 已知边界：字体度量依赖本机字体文件，容器字体不同则回退并记录，误差阈值放宽到 15%；
  LibreOffice 行高已在 Windows 26.8 校准（1.20×字号），Ubuntu GitHub Actions 平台目录预检已通过
  （mock 资产）；平台隐藏案例仍可能不同；修复循环实现 R1/R2/R3；表格不支持与图同页（记 deviation），
  多行表头/合并单元格字号行高为估算；
  题注裁切为启发式（needs_review）；背景渐变/图片以均值与 p10/p90 样本近似；
  图片越界检查需 PyMuPDF，缺失时 pypdf 回退；pptx_min 兜底无备注/继承、表格退化为文本。
