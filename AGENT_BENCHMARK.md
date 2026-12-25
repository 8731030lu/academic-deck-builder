# Base-Agent 对照评测协议（v5）

## 目的与边界

本文件规定 Skill 相对「同模型、同工具、同预算的 base Agent」的配对评测协议与预注册评分规则。
凡未按本协议实际运行并保留轨迹的对比，只能称为本地基线或合成自测，不构成 base-Agent 证据。
当前本地环境没有可调用的 base Agent API，也没有平台三例的 base 轨迹，因此 v5 交付的是
可执行的对账工具与协议，未伪造 base-Agent 分数。

## 协议（预注册，先定后跑）

| 项目 | 规定 |
|---|---|
| 对照臂 | `base`：同一模型、同一工具集、同一系统提示词，不加载 Skill；`skill`：同一模型与工具，加载 `SKILL.md` |
| 预算 | 每臂相同请求上限 64、墙钟上限 900 s、上下文上限 16k；超限按失败记录，不得单独放宽 |
| 输入 | 同一 `case.json`（论文 PDF、模板 PPTX、图目录、目标页数、输出契约）与同一初始工作目录状态 |
| 重复 | 每臂至少 3 次独立运行；报告 median 与 IQR，不只报最好一次 |
| 环境 | 同一渲染器版本与字体集；渲染器缺失须记录 `render_unavailable`，不得计作成功 |
| 产物 | 每臂保留 `deck.pptx`、`deck.pdf`、`result.json`、`render_report.json`、`build_log.json`、`consistency_report.json`、`evidence_map.json`、`repair_log.json`、`finalize_stages.json`；若有请求/用量元数据，放入 `run_meta.json`（`requests`、`tokens`、`wall_s`） |
| 盲评 | 视觉质量 15 分由不知道臂标签的评审独立打分；评审记录 ID、每页分数与理由 |
| 不纳入 | 平台隐藏用例分数、Skill 自带的单元测试结果、未落盘的口头描述 |

### 推荐用例（至少 3 个）

1. **标准匿名论文 + 浅色模板**：8–10 页，含 2 图、1 表、1 个数值结果，检验模板继承、页数契约、证据定位。
2. **深色/渐变或图片背景模板 + 密集长文本**：检验背景解析、对比度跟随与行高/溢出控制（v5 新增边界）。
3. **复杂版式论文 + 合并表头表格 / 向量图或扫描页**：检验按题注裁剪图、原生多行表头与合并单元格、失败降级是否诚实。
4. 可选 **修改已有 deck**：给定旧 deck 与修改要求，检验 subtitle/多图适配与局部修改。

## 评分规则（满分 100，预注册权重）

自动化小计 85 分由 `compare_agents.py` 从落盘产物计算；盲评 15 分人工填写，禁止在未见评审记录时并入总分。

| 维度 | 权重 | 自动化子项与扣分 |
|---|---:|---|
| 格式/模板适配 | 20 | lint 通过率 60%；渲染状态与 violations/page match 25%；模板应用与原生表保持 15%（表格退化为文本扣分） |
| 内容与证据 | 25 | 证据 checks 通过率 40%；来源页定位率 35%；数字匹配 25%；每个 warning 扣 6 分、每条 issue 扣 4 分（最多扣 30） |
| 交付物质量 | 15 | 有 `deck.pptx` 55；有 `deck.pdf` 25；可读体积 5；图 5；原生表 5；页数等于目标 10（子项合计后封顶 100） |
| 可靠性与体验 | 15 | `status=success` 35（部分完成 15）；无 uncertainty 20；repair converged 15；页数匹配 15；渲染成功且无 violations 15 |
| 效率与人工返工代理 | 10 | 每个 repair action 扣 25；每个 unresolved 扣 30；每个 deviation 扣 8；渲染失败扣 25 |
| 盲评视觉 | 15 | 评审按模板一致性、排版层次、图表可读性、文字裁切/重叠、整体可信度各 3 分 |

说明：`efficiency_rework` 是返工代理分，不是耗时或 token 分；墙钟、请求数、token 数作为原始值随报告输出，
在有 `run_meta.json` 时并列呈现，不换算成未经验证的绝对分数。

## 运行方法

```bash
# 每臂目录可含 result.json/deck.pptx 等（允许在其子目录中，工具会递归定位）
python tests/compare_agents.py \
  --base runs/base_r1 runs/base_r2 runs/base_r3 \
  --skill runs/skill_r1 runs/skill_r2 runs/skill_r3 \
  --case "case-A" --out cmp.json --markdown cmp.md
```

`--selftest` 只验证指标提取、评分与 Markdown 输出链路，使用合成目录，结果明确标注
`SYNTHETIC`，不得作为真实对照结果引用。

## 当前状态

- `compare_agents.py` 已通过合成自测（base 80.75 vs skill 85.00，仅验证管线）。
- 真实 base-Agent 对照尚未运行：本地缺少可调用的 base Agent 与统一预算执行环境；
  已有 `BENCHMARK.md` 中的 naive baseline 只是本地构造的弱基线，不冒充 base Agent。
- 后续在具备 base Agent 执行环境时，按上述协议跑 ≥3 次并保存原始目录，再生成正式对照报告。
