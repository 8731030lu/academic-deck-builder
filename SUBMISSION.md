# SUBMISSION.md — 学术 PPT 模板与格式适配 Skill（academic-deck-builder）

## 好任务：解决什么真实问题，为什么值得做

科研汇报的核心动作是"把论文变成 PPT"，而现有 Agent 或工具普遍止步于"看起来像一份 PPT"：
论文整段粘进默认模板、母版与版式从未被继承、文本框溢出后把字号压到不可读、图表拉伸变形、
图号与正文引用错位、只有封面和前三页换了模板、导出 PDF 后字体被替换或图片丢失。这类产物
无法进入真实科研流程，返工与人工核对成本极高。

本作品把该任务定义为**可验证的工程问题**，只承诺三件可复核的事：指定模板被真实套用
（母版→版式→占位符继承关系可查）；页内文字、数字、图号与源论文一致（逐页证据映射）；
整册版式与导出结果可由他人按记录复跑、逐页核对。值得做，是因为它把"学术 PPT"从主观排版
作业变成可检查、可复用、可持续改进的流程。

## 好作品：Skill 怎么用，关键流程、输入输出与适用条件

**适用条件**：给定研究材料（论文 PDF、图表、可选旧 deck）与一个带母版/版式的 PPT 模板
（组织方固定案例即此形态）；语言中英均可；目标听众与时长/页数可在 case.json 给定。

**关键流程**（8 个阶段，重活全部在脚本内）：
1. 环境探测（01）：确认 python-pptx/soffice/pdftotext/字体，决定后端与渲染路径；
2. 论文盘点（02）：逐页文本 + 图表清单（页/bbox）+ 页 PNG 预览；
3. 主线提取：Agent 写 mainline.json（问题/方法/结果/局限，每条带页码定位）；
4. 模板盘点（03）：版式/占位符/主题字体/主题色清单；
5. 页面设计：Agent 写 deck_spec.json（页级主张、图引用、讲稿备注、来源页脚）；
   旧 deck 适配走 04b（内容原样搬运→版式重映射）；
6. 构建（04）：真实版式添加、占位符填充、字号阶梯 + 溢出检测、图片等比适配、
   中英文字体双 run、主题色、页脚/页码统一；全部决策写入 build_log；
7. 渲染复核（05）：soffice→PDF→逐页 PNG，页数/字体替换/空页检查 + Agent 逐页目检；
8. 证据映射（06）：逐页 claim+src+图+备注+渲染状态，数字与论文全文交叉比对；
   最终产出 result.json（case_id + output_contract 字段 + status/uncertainty/change_log）。

**输入**：/input/case.json（含约束与 output_contract）、/input/task.md、论文 PDF、模板 PPTX、
图目录、（可选）旧 deck。**输出**：/app/output/deck.pptx（可编辑）、deck.pdf、逐页 PNG、
evidence_map.json、render_report.json、build_log.json、mainline.json、result.json、CHANGE_LOG.md。

**异常处理**：模板缺失→标准版式兜底并降级标注；版式/占位符缺失→打分降级+自建容器+删除残留
占位符；溢出→缩字至地板后拆页；字体缺失→按清单回退并记录替换；缺图→占位框+missing 标记；
导出失败→重试一次后如实降级，不伪造预览。全部处置写入 deviations/change_log。

**可复用资源**：scripts/ 十个脚本（stdlib + python-pptx 可选依赖）、METHOD.md 规则细则、
EXAMPLE.md 调用示例、SKILL.md 执行流程。修改规则即改脚本，文本资源 <2MB、无二进制。

## 好效果：对比与增益

- 相对"基础 Agent 常见做法"（整段粘贴、默认模板、无渲染复核）：
  - 质量：真实继承（逐页可查 layout→master）、数字/图号与论文交叉校验（06 脚本自动比对）、
    渲染 PDF/PNG 与 pptx 一致性记录；
  - 效率：单册全流程 ≤8 次模型请求（脚本承担排版/适配/校验），批量返工集中在明确的
    overflow/deviations 清单上，逐条可定位；
  - 可靠性：确定性强（无随机参数）、可重复运行、失败路径显式（*_FAIL + 处置表）。
- 验证方式：平台以三个固定案例、基础 Agent 与 Skill Agent 同输入对照、白板固定；
  本作品以 build_log/evidence_map/render_report 的逐页记录支撑公平对照。
- 已知边界：文本溢出估计为经验公式（±15%），以渲染目检兜底；python-pptx 完全不可用时
  pptx_min 兜底无模板继承（如实降级）；无 soffice 时不伪造预览。
