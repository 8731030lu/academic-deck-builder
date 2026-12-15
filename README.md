# academic-deck-builder

学术 PPT 模板与格式适配 Skill（Agentic Science Playground 题目 **ppt-710fbc72** 的作品）。

把论文或研究材料组织成结构清楚、证据可追溯、可编辑、真正套用指定模板的学术汇报 PPTX：
- **模板真套用**：逐页记录 slide→layout→master 与占位符继承关系，复核可查；
- **内容对得上**：页内文字、数字、图号与源材料逐条交叉校验（`06` 脚本）；
- **结果可复跑**：完整日志链（pdf_report → mainline → deck_spec → build_log → render_report → evidence_map）+ 导出件。

## 目录

| 文件 | 内容 |
|-|-|
| `SKILL.md` | Skill 本体：8 阶段执行流程、硬性规则、异常处置表、输出契约 |
| `SUBMISSION.md` | 好任务 / 好作品 / 好效果（提交说明） |
| `METHOD.md` | 方法与规则细则（版式映射、字号阶梯、等比缩放、deviation 字典、deck_spec schema） |
| `EXAMPLE.md` | 最小调用示例（示意输入输出，非正式案例结果） |
| `CHANGE_LOG.md` | 版本记录 |
| `scripts/` | 10 个 Python 脚本（stdlib + python-pptx 可选依赖，无二进制资源） |

## 快速开始

```bash
python3 scripts/01_env_probe.py /app/work
python3 scripts/02_pdf_inventory.py /input/paper.pdf /app/work
python3 scripts/03_template_inspect.py /input/template.pptx /app/work
# Agent 写 /app/work/mainline.json 与 /app/work/deck_spec.json（schema 见 METHOD.md）
python3 scripts/04_deck_build.py /app/work/deck_spec.json /input/template.pptx /app/output/deck.pptx /app/work
python3 scripts/05_render_check.py /app/output/deck.pptx /app/output
python3 scripts/06_evidence_map.py /app/work/mainline.json /app/work/deck_spec.json \
  /app/work/build_log.json /app/output/render_report.json /app/output/evidence_map.json \
  /app/work/pdf_report.json
```

旧 deck 适配模式：先跑 `scripts/04b_deck_adapt.py <old.pptx> /app/work` 生成 spec 骨架，补齐来源定位后按上述流程构建。

完整调用说明与异常处置见 `SKILL.md`。
