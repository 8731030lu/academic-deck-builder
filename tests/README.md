# tests/ — 本地回归、Linux 预检与合成对照（非官方评测）

> 这些脚本只用于本地验证与可复现实验，**不参与平台评测**，也不包含任何正式案例答案。

## 跨平台平台布局预检（v5，推荐先跑）

`platform_preflight.py` 按真实平台目录组织（`skills/weekly-skill`、`input`、`work`、`output`）
运行 01/02/03 → `09_finalize.py`，校验结果契约、页数、产物、模板继承、0 violations 与降级路径：

```bash
python -m pip install -r tests/requirements-dev.txt
python tests/make_test_assets.py
python tests/platform_preflight.py --skill . --assets tests/assets --fixtures tests/fixtures \
  --out preflight_report.json --check-fallbacks
```

- 有 `soffice` 时自动使用真实 LibreOffice；同时验证无渲染器时诚实返回 `render_unavailable`
  以及 `FORCE_PPTX_MIN=1` 兜底；
- GitHub Actions 工作流模板保存在 `ci/linux-ci.yml.template`（在 Ubuntu 上安装
  LibreOffice/poppler/Noto CJK 字体并运行同一预检，附 `compare_agents.py --selftest`）。
  当前仓库 token 无 `workflow` scope，无法直接推送 `.github/workflows/linux-ci.yml`；
  启用方式：用 GitHub 网页新建该文件并粘贴模板内容，或换有 `workflow` 权限的 token 后
  复制为 `.github/workflows/linux-ci.yml` 再推送。

## 运行 19 项历史回归（v3，A7–A26，Windows + PowerPoint COM）

旧版 `run_tests.py` 保留用于 v3 历史复核；v5 功能测试（A7–A33 共 26 项）在本地工作区
`bohrium/local-test/run_v5_tests.py` 中运行（含真实 soffice、题注裁切、背景与复杂表格）。
运行环境：Python 3.10+、Windows + PowerPoint（本地渲染夹具用 COM 导出 PDF）。

```bash
python -m pip install -r requirements.txt
python -m pip install -r tests/requirements-dev.txt
python tests/make_test_assets.py      # 生成 tests/assets/（模板、论文、图、case.json）
python tests/run_tests.py             # 自举主案例后跑 A7–A26，输出 tests/test_report_v3.json
```

测试会自建 `tests/_work/`、`tests/_out/`（均为生成物，已加入 .gitignore）：
- 生成合成素材（`make_test_assets.py`：11 版式模板、6 页论文含 Fig.1/2、fig*.png、case.json）；
- 运行 01/02/03 环境/论文/模板探测；
- 复制 `fixtures/mainline.json` 与 `fixtures/deck_spec.json`（合成主案例），运行一次
  `09_finalize.py` 生成主 deck；
- 跑 A7–A26：长标题阶梯、cover 裁切、多图 grid、字体回退、低对比度、无渲染器、
  数字错配、修复循环、度量精度、页级证据错引、finalize 契约、max-slides 硬约束、
  figures[] 多图证据、深色模板颜色、伪 soffice 分支、FORCE_PPTX_MIN、--no-previews、
  无 PyMuPDF 的 pypdf 图抽取回退、CJK 字宽探针。

## 运行合成基准（B0 vs 当前 Skill）

```bash
python tests/benchmark.py             # 输出 tests/_bench/bench_summary.json
```

- **B0 朴素**：python-pptx 默认 4:3 模板、固定 28/16pt、图片硬拉伸、无页脚/备注/继承；
- **Skill**：`scripts/08_repair_loop.py`（04+05 有界修复循环）+ 07 lint；
- 两者同一模板、同一合成 7 页 spec、同一 PowerPoint COM 渲染夹具、同一 05/07 解析；
- 不调用 LLM，仅测脚本+渲染耗时；结果不是官方分数，也不能代表其他机器/案例的绝对值。

## 已知限制

- 渲染依赖 PowerPoint COM（Windows）；无 COM 时依赖渲染的测试会失败/跳过，不会伪造预览。
- A26 的字体探针使用 Windows `simsun.ttc` / `arial.ttf`；其他系统会跳过该用例。
- 合成素材由 `make_test_assets.py` 现场生成，不提交任何二进制 fixture。
