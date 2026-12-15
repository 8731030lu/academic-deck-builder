# EXAMPLE.md — 最小调用示例（示意输出，非正式案例结果）

> 以下输入与输出均为**示意**（synthetic），只用于说明接口与完整调用流程；
> 正式案例由平台提供，Skill 不依赖任何示例内容。

## 输入

```
/input/case.json          # {"case_id":"demo-1","paper":"/input/paper.pdf","template":"/input/tpl.pptx",
                          #  "slide_count":10,"audience":"组会","duration_min":20,
                          #  "output_contract":{"report_url":null,"slide_count":10}}
/input/paper.pdf          # 6 页论文（含 Fig. 1-3）
/input/tpl.pptx           # 模板：标题幻灯片/节标题/标题和内容/两栏内容/图片与标题/结束
/input/figs/fig1.png      # 论文图（若论文未内嵌）
```

## 调用序列（Agent 按 SKILL.md 执行）

```bash
python3 $S/01_env_probe.py /app/work
python3 $S/02_pdf_inventory.py /input/paper.pdf /app/work
python3 $S/03_template_inspect.py /input/tpl.pptx /app/work
# Agent 通读 pdf_report.json 后写 /app/work/mainline.json、/app/work/deck_spec.json
python3 $S/04_deck_build.py /app/work/deck_spec.json /input/tpl.pptx /app/output/deck.pptx /app/work
python3 $S/05_render_check.py /app/output/deck.pptx /app/output
python3 $S/06_evidence_map.py /app/work/mainline.json /app/work/deck_spec.json \
  /app/work/build_log.json /app/output/render_report.json /app/output/evidence_map.json \
  /app/work/pdf_report.json
# Agent 写 /app/output/result.json 与 CHANGE_LOG.md
```

## 示意输出片段

`/app/work/deck_spec.json`（第 4 页，结果页）：
```json
{"id": 4, "role": "two_col", "layout": null,
 "title": "主要结果：X 使精度提升 3.2%",
 "title_src": "p.4 §3.1",
 "bullets": [
   {"text": "X 条件下 F1 = 92.7（基线 89.5）", "level": 0, "src": "p.4 Table 2"},
   {"text": "增益来自步骤 B（消融，Fig. 2）", "level": 0, "src": "p.4 Fig. 2"}],
 "figure": {"file": "/input/figs/fig2.png", "ref": "Fig. 2", "caption": "消融实验",
            "src": "p.4 Fig. 2", "fit": "contain", "side": "right"},
 "note": "强调 3.2 个百分点的来源是 B 模块；提示听众对照 Fig. 2 右栏。",
 "footer": "来源: p.4 §3.1 Table 2"}
```

`/app/output/build_log.json`（该页）：
```json
{"id": 4, "role": "two_col",
 "layout": {"idx": 3, "name": "两栏内容"}, "layout_reason": "pattern:两栏内容",
 "master": "Office Theme",
 "deviations": [],
 "fit": {"box_h_in": 5.2, "est_h_in": 1.9, "overflow": false, "sizes": [18, 16, 14], "shrunk_from": null},
 "figure": {"ref": "Fig. 2", "region": "right", "box": [7.5, 1.5, 5.4, 4.6],
            "placed": {"w": 5.4, "h": 3.6, "scale": 0.72, "fit": "contain"}}}
```

`/app/output/result.json`（示意）：
```json
{"case_id": "demo-1", "status": "success",
 "outputs": {"deck_pptx": "/app/output/deck.pptx", "deck_pdf": "/app/output/deck.pdf",
             "evidence_map": "/app/output/evidence_map.json", ...},
 "main_result": {"slides": 10, "template_inheritance": true, "render_consistent": true,
                 "figures_used": ["Fig. 1", "Fig. 2"]},
 "uncertainty": [], "change_log": ["v0.1.0 初始构建"],
 "report_url": null, "slide_count": 10}
```
