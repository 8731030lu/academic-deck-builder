# v6 候选验证报告（2026-12-26）

## 简要结论

- **v6 候选**：以 v4 脚本（v3 平台最高分路线的本地精炼版）为基线，恢复旧 deck 适配为显式主路径，
  新增 `spec_preflight.py`，并回移 v5 的两个确定性修复（图片占位符清理、09 刷新旧 lint 报告）。
- **自动化**：`bohrium/local-test/test_report_v6.json`，A7–A32 **25/25 通过**。
- **干净环境冷启动**：`bohrium/local-test/cleanroom_v6_report.json`，v6 复制到隔离
  `skills/weekly-skill`，只用新 `input/work/output`（无预生成 work 报告），真实 soffice 下
  普通论文 9/9 与旧 deck 3/3 均 `status=success`、lint 12/12、0 violations、0 evidence issues；
  旧 deck 未填骨架 preflight 返回 1；同目录伪造旧 `consistency_report.json` 后重跑 09 确认被刷新。
- **真实材料端到端**（真实 LibreOffice 26.8.4.1 渲染）：
  - `Attention Is All You Need`（真实 15 页论文 PDF）+ 真实模板：9 页，
    `FINALIZE_SUCCESS`，lint 12/12，渲染 violations=0，evidence issues=0；
    27 条 claim 全部完成页级核对，19 个数字核对且 0 missing。
  - 旧 deck 适配：3 页起始 deck 经 `04b → spec_preflight → 09`，
    `FINALIZE_SUCCESS`，`main_result.adapted=true`，`adapt_map.json` 已复制。
- **平台状态**：未提交平台；平台配额 remaining=1，保留最后的提交机会；v3 评分快照未改动。
  GitHub：已合并到 `main`（`v6-candidate` 分支保留）并通过 Actions `linux-preflight`
  （run `51952771665`）。

## v6 变更

1. **旧 deck 主路径**：`SKILL.md` Step 0 检查 `case.json` 的 `existing_deck`/`existingDeck`/`start_deck`
   字段；Step 2 要求先运行 `04b_deck_adapt.py <existing.pptx> /app/work`，保留
   `meta.adapted=true`、`meta.source_existing_deck`、`adapted_from` 与 `adapt_map.json`。
   `04b` 同时写出 `deck_spec.adapted.json` 骨架副本，并将工作目录/图片路径规范为绝对路径。
2. **spec 预校验**：新增 `scripts/spec_preflight.py`，在 09 前检查：
   - `slides` 数量必须等于 `case.slide_count`（09 的 success 条件就是精确相等）；
   - role 合法、标题/内容页 `title_src`、bullet `src`（closing 豁免）、非 title/closing 页 `note`；
   - 图片路径/图号 `ref`/caption/src，以及 ref 是否在页面文本中被引用；
   - `table` 结构（headers/rows/src、列宽一致、禁止与图片同页）；
   - case 提供旧 deck 时必须 `meta.adapted=true` 且 `adapt_map.json` 存在、有 `adapted_from`。
   输出 `SPEC_PREFLIGHT_OK/FAIL` 与 `spec_preflight_report.json`；真实材料/旧 deck 相对路径按
   `workdir`/spec/case 目录/当前目录解析。
3. **从 v5 回移的修复**：04 图片占位符布局改用普通图片 shape 并移除空占位符
   （`picture_ph_used=false`），避免留空占位符；09 在 06 之前刷新
   `OUTDIR/consistency_report.json`，并复制 `adapt_map.json`、`deck_spec.adapted.json`、
   `spec_preflight_report.json`，在 `result.json` 记录 `main_result.adapted/adapt_map`。
4. **图页版式**：04 的 figure 角色优先 `Title Only`/`仅标题`（缺失时回退 `Picture with Caption`），
   真实论文验证中图页标题回到顶部，两图画廊由上下堆叠改为并排，视觉可读性更好。
5. **SKILL/文档**：入口仍保持单路径精简（约 11.8KB），补充 Step 0/2、旧 deck 适配、Step 4 预检、
   `FINALIZE_SUCCESS` 交付信号与页数=目标的硬约束；README/SUBMISSION/CHANGE_LOG/BENCHMARK 更新到
   v6 候选，并明确 v6 未提交平台。

## 验证证据

- 自动化：`bohrium/local-test/test_report_v6.json`
  - v4 全回归 A7–A29（22 项）通过；
  - A30 `spec_preflight`：合法 spec 通过；缺 note/src/图片文件被拦截；旧 deck 未适配被拦截；
  - A31 旧 deck 主路径：`04b → preflight → 09` 成功，产物与 `adapted` 证据齐全；
  - A32 真实 Attention 论文/模板：9 页成功，claims/数字核对、Fig. 1/Fig. 2 与原生表格均被使用。
- 真实材料手工产物：
  - 论文 deck：`bohrium/local-test/real-v6/output/result.json`，
    预览拼图 `bohrium/local-test/real-v6/contact_sheet.png`；
  - 旧 deck 适配：`bohrium/local-test/adapt-v6/output/result.json`；
  - 真实论文结果要点：`status=success`、`slides=9/target=9`、`lint=12/12`、
    `render_violations=0`、`evidence_issues=0`、`claims=27`、`numbers_checked=19`、
    `numbers_missing=0`、`figures_used=["Fig. 1","Fig. 2"]`、1 张 4 行 3 列原生表格；
  - 旧 deck 适配结果要点：`status=success`、`slides=3/target=3`、`lint=12/12`、
    `adapted=true`、`adapt_map.json`/`deck_spec.adapted.json` 已复制到输出目录。

## 提交前检查结论（2026-12-26）

- **干净环境**：已验证，不依赖预生成报告或本地 fixture 路径；`cleanroom_v6_report.json` 中
  `all_ok=true`。
- **`slide_count` 语义**：平台局部契约（`submission-ppt-710fbc72.zip` 早期 SKILL、`local-test/case.json`、
  `real-v6/input/case.json`）均使用顶层 `slide_count`；v6 的精确相等与 09 success 条件一致。
  额外发现早期合成 `ab-eval` 实验使用 `constraints.max_slides`/`output_contract.page_count` 与
  `starting_deck_pptx` 变体，但该 schema 不是当前平台样例契约；`spec_preflight` 的
  `find_existing_deck` 已可识别 `starting_deck_pptx`，SKILL 文案已补充该字段名。
- **包审计**：25 个文件、352,743 bytes、最大单文件 28,252 bytes；无 `__pycache__`、无本地
  `C:\Users` 绝对路径、无 `PLAYGROUND_TOKEN`/Bearer 等令牌字符串；Linux 路径/渲染调用静态检查
  未发现 Windows 专属硬编码。
- **Linux 实际容器验证**：已通过 GitHub Actions `ubuntu-latest`（run `51952771665`，
  job `160628158309`）：
  - apt 安装 `libreoffice-impress`、`poppler-utils`、`fonts-noto-cjk`；
  - `tests/platform_preflight.py --skill . --check-fallbacks` 成功，且已把 v6 `spec_preflight.py`
    与 `tests/linux_v6_cleanroom.py`（普通 8 页 + 旧 deck 3 页）纳入该 job；
  - workflow 结论 `completed successfully`，artifact `linux-preflight-report` 已生成。
- **GitHub 状态**：`bohrium/gh-stage` 的 `main` 已 fast-forward 到 v6（并保留 `v6-candidate` 分支）；
  Ubuntu CI 已通过；v6 尚未平台提交。

## 复现命令（核心）

```bash
# 真实论文 + 真实模板
S=bohrium/v6/scripts
python3 $S/spec_preflight.py bohrium/local-test/real-v6/input/case.json \
  bohrium/local-test/real-v6/work/deck_spec.json \
  --workdir bohrium/local-test/real-v6/work
python3 $S/09_finalize.py bohrium/local-test/real-v6/input/case.json \
  bohrium/local-test/real-v6/work/deck_spec.json \
  bohrium/local-test/real-v6/input/template.pptx \
  bohrium/local-test/real-v6/output \
  bohrium/local-test/real-v6/work

# 自动化回归（Windows PowerPoint COM 渲染夹具）
python3 bohrium/local-test/run_v6_tests.py
```

## 已知边界

- 真实材料验证使用本机 LibreOffice 26.8；容器内字体/行高与 PowerPoint 母版仍有差异，平台复跑才代表最终环境。
- 真实基础 Agent 对照与平台三维评分仍未验证；本次未提交平台，因此不宣称 v6 的平台增益。
- `spec_preflight` 是静态契约检查，不替代 05 渲染实测与 06 证据核对；`WARN` 项仍需 Agent/用户逐条判断。
- v5 的复杂功能（caption 裁图、渐变背景恢复、复杂表格合并、Windows LibreOffice 校准）未合入 v6，
  以避免再次稀释主路径；若真实平台复跑证明需要，再按单一功能单独评估。
