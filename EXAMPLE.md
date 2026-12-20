# EXAMPLE.md — 最小调用示例（示意输出，非正式案例结果）

> 以下输入与输出均为**示意**（synthetic，取自本地 mock 案例的结构），只用于说明接口与完整调用
> 流程；正式案例由平台提供，Skill 不依赖任何示例内容。

## 输入

```
/input/case.json          # {"case_id":"demo-1","paper":"/input/paper.pdf","template":"/input/tpl.pptx",
                          #  "slide_count":8,"audience":"组会","duration_min":15,
                          #  "output_contract":{"report_url":null,"slide_count":8}}
/input/paper.pdf          # 6 页论文（含 Fig. 1-2）
/input/tpl.pptx           # 模板：标题幻灯片/节标题/标题和内容/两栏内容/图片与标题/结束（11 版式）
/input/figs/fig1.png      # 论文图（若论文未内嵌）
```

## 调用序列（Agent 按 SKILL.md 执行）

```bash
python3 $S/01_env_probe.py /app/work
python3 $S/02_pdf_inventory.py /input/paper.pdf /app/work
python3 $S/03_template_inspect.py /input/tpl.pptx /app/work
# Agent 通读 pdf_report.json 后写 /app/work/mainline.json、/app/work/deck_spec.json
python3 $S/09_finalize.py /input/case.json /app/work/deck_spec.json /input/tpl.pptx /app/output /app/work
# 09 依次执行 metrics→planner→08 修复循环→05 终检→07 lint→06 证据映射，复制中间件并写 result.json
# 若 result.json 的 uncertainty/evidence issues 指出问题：只改 deck_spec 对应页后重跑 09
```
（分步排障时才单独运行 layout_metrics / layout_planner / 04 / 05 / 08 / 07 / 06；脚本与 09 内部一致）

## 示意输出片段

`/app/work/deck_spec.json`（第 5 页，结果页，含多图与 cover）：

```json
{"id": 5, "role": "two_col", "layout": null,
 "title": "主要结果：F1 从 89.5 提升到 92.7",
 "title_src": "p.4 §3.1",
 "bullets": [
   {"text": "F1 = 92.7，较基线 89.5 提升 3.2", "level": 0, "src": "p.4 Table 2"},
   {"text": "增益来自残差门（消融，Fig. 2）", "level": 0, "src": "p.4 Fig. 2"}],
 "figure": {"file": "/input/figs/fig2.png", "ref": "Fig. 2", "caption": "Fig. 2 消融实验",
            "src": "p.4 Fig. 2", "fit": "cover", "side": "right"},
 "note": "强调 3.2 个百分点的来源是残差门；提示听众对照 Fig. 2。",
 "footer": "来源: p.4 §3.1 Table 2"}
```

`/app/work/build_log.json`（该页，schema 2.0，字段结构示意）：

```json
{"id": 5, "role": "two_col",
 "layout": {"idx": 3, "name": "两栏内容"}, "layout_reason": "pattern:两栏内容",
 "master": "Office Theme",
 "title_fit": {"size": 28, "lines": 1, "height_in": 0.467, "fits": true,
               "rule": "R-TITLE-OK", "ladder": [28, 24, 20], "box": [9.0, 1.25]},
 "fit": {"box_h_in": 4.95, "box_w_in": 4.42, "box_xywh_in": [0.5, 1.75, 4.42, 4.95],
         "est_h_in": 1.24, "overflow": false, "sizes": [18, 16, 14], "rule": "R-BODY-OK",
         "paragraphs": [{"level": 0, "size": 18, "lines": 1, "line_factor": 1.2},
                        {"level": 0, "size": 18, "lines": 1, "line_factor": 1.2}]},
 "figures": [{"ref": "Fig. 2", "cell": [7.47, 1.5, 5.42, 4.88],
              "placed": {"x": 7.47, "y": 1.5, "w": 5.42, "h": 4.88, "fit": "cover",
                         "crop": {"left": 0.1876, "right": 0.1876, "top": 0.0, "bottom": 0.0},
                         "aspect_ratio_error": 0.0}}],
 "decisions": {"title": "R-TITLE-OK", "body": "R-BODY-OK", "figures": "R-FIG-COVER"},
 "deviations": [], "footer": "来源: p.4 §3.1 Table 2"}
```

`/app/output/render_report.json`（摘要，schema 2.0）：

```json
{"schema_version": "2.0", "status": "rendered", "render_engine": "soffice",
 "page_count_pptx": 8, "page_count_pdf": 8, "page_count_match": true,
 "page_size_pt": [959.95, 540.0],
 "per_page": [{"page": 5, "n_words": 28, "token_coverage": 1.0, "unmatched": [],
               "measured_body_line_span_in": 0.886, "predicted_body_span_in": 0.887,
               "body_box_bottom_in": 6.7, "measured_body_bottom_in": 2.9,
               "violations": 0}],
 "violations": [], "notes_present_pages": [1,2,3,4,5,6,7,8], "issues": []}
```

`/app/output/consistency_report.json`（摘要）：

```json
{"schema_version": "2.0", "slides": 8,
 "summary": {"total": 12, "passed": 12, "failed": 0, "pass_rate": 1.0},
 "checks": [{"id": "picture_aspect", "passed": true, "failed_count": 0, "failures": []}]}
```

需要修复时，`/app/work/repair_log.json`（示意）：

```json
{"schema_version": "2.0", "converged": true, "status": "converged", "final_slide_count": 3,
 "rounds": [
   {"round": 0, "violations": [{"page": 1, "type": "body_box_overflow"}],
    "actions": [{"rule": "R3-SPLIT", "slide": 1, "bullets": "3 -> 2 + 1", "second_title": "溢出修复测试（续）"}]},
   {"round": 1, "violations": [{"page": 1, "type": "body_box_overflow"}],
    "actions": [{"rule": "R3-SPLIT", "slide": 1, "bullets": "2 -> 1 + 1", "second_title": "溢出修复测试（续）"}]},
   {"round": 2, "violations": [], "actions": [], "converged": true}]}
```

`/app/output/result.json`（示意，09_finalize 自动写出）：

```json
{"case_id": "demo-1", "status": "success",
 "outputs": {"deck_pptx": "/app/output/deck.pptx", "deck_pdf": "/app/output/deck.pdf",
             "previews": "/app/output/pages/", "evidence_map": "/app/output/evidence_map.json",
             "render_report": "/app/output/render_report.json", "build_log": "/app/output/build_log.json",
             "consistency_report": "/app/output/consistency_report.json",
             "repair_log": "/app/output/repair_log.json", "mainline": "/app/output/mainline.json"},
 "main_result": {"slides": 8, "slide_count_target": 8, "slide_count_ok": true,
                 "template_inheritance": true, "render_consistent": true, "render_engine": "soffice",
                 "render_violations": 0, "repair_rounds": 1, "repair_status": "converged",
                 "lint_passed": 12, "lint_total": 12, "lint_failed": [],
                 "evidence_issues": 0,
                 "source_checks": {"claims": 28, "with_page_locator": 28, "page_checked": 28,
                                   "numbers_checked": 16, "numbers_missing": 0, "weak_text_claims": 0},
                 "figures_used": ["Fig. 1", "Fig. 2"], "deviations": [], "elapsed_s": 15.7},
 "uncertainty": [], "change_log": ["v3.0.0 deterministic finalize: ..."],
 "report_url": null, "slide_count": 8}
```

（另：`build_log.json` 顶层含 `colors`/`background`；`evidence_map.json` 含 `src_checks` 与每页
`figures[]`；`finalize_stages.json` 记录每个 stage 的退出码/耗时；`src_checks` 全 0 缺失表示
每条走页码定位的 claim 的数字都在所指页文本中命中。）
