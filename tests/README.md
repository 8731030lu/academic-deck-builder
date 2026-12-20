# tests/ — 本地回归与合成对照（非官方评测）

> 这些脚本只用于本地验证与可复现实验，**不参与平台评测**，也不包含任何正式案例答案。
> 运行环境：Python 3.10+、Windows + PowerPoint（本仓库的本地渲染夹具用 COM 导出 PDF）。
> 在其他系统上，可把 `tests/hook_render_pdf.py` 替换为 `soffice --headless --convert-to pdf`
> 的等价钩子，或直接设置 `RENDER_HOOK`。

## 安装

```bash
python -m pip install -r requirements.txt
python -m pip install -r tests/requirements-dev.txt
```

## 运行 19 项回归（A7–A26）

```bash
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
