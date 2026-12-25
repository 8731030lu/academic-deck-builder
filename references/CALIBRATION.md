# LibreOffice 行高与渲染校准（v5）

## 环境

- 引擎：Windows LibreOffice **26.8.4.1**，`C:\Program Files\LibreOffice\program\soffice.com`
  （`winget` 安装；不在默认 PATH 时由测试显式前置）。
- 校准脚本：`bohrium/local-test/calibrate_soffice.py`；原始结果：
  `bohrium/local-test/calibration_soffice.json`。
- 方法：用 v5 脚本与 mock 模板生成 6 页校准 deck；真实 soffice 转 PDF；`pdftotext -bbox`
  读取每行 bbox；按行中心聚类计算行距与行间 pitch。
- 同时验证真实 soffice 渲染路径：`render_engine="soffice"`、页数一致、**0 render violations**。
- 说明：本机缺少 `pdffonts`，字体替换检查被跳过并记入 `render_issues`，不伪造该检查通过。

## 实测结果

| 页 | 内容 | 字号 | 行数 | 实测 line pitch | 因子 (pitch/size) | 备注 |
|---|---|---:|---:|---:|---:|---|
| 1 | 中文长 bullet | 18pt | 4 | 21.6pt | **1.20** | 行间 span 0.90in；05 预测 0.90in |
| 2 | 英文长 bullet | 18pt | 4 | 21.6pt | **1.20** | 与中文一致 |
| 3 | 4 个单行段落 | 18pt | 4 | 31.2pt | 1.733 | 段间距实测 9.6pt；模型 pitch 31.92pt（高 2.3%） |
| 4 | 正文 | 14pt | 3 | 16.8pt | **1.20** | — |
| 5 | 正文 | 24pt | 4 | 28.8pt | **1.20** | — |
| 6 | 标题两行 | 20pt | 2 | 24.0pt | **1.20** | 标题行高同样 1.20× |

结论：

- LibreOffice 26.8 对 14/18/20/24pt 的行距因子均为 **1.20×字号**，与 v4/v5 采用的行高模型一致；
  A30 测试用真实 soffice 校验 05 的 `predicted_body_span_in` 与 `measured_body_line_span_in`
  （容差 max(0.06in, 6%)），并检查页数匹配与 0 violations。
- 段落间距：模型按 0.20×行高估算（18pt 时 4.32pt space_before，pitch 31.92pt）；LibreOffice
  实测 space_before ≈ 0.20×字号 = 3.6pt，pitch 31.2pt。模型偏保守（预测更高），不会导致低估溢出。
- 05 每次 soffice 转换使用输出目录内独立 `-env:UserInstallation`（`.lo_profile`），避免连续渲染
  的 profile 锁冲突；该 profile 目录不作为交付物。

## 残余风险（未验证边界）

1. 平台容器为 Linux，LibreOffice 版本与已安装字体集可能与 Windows 26.8.4.1 / 本机字体不同；
   东亚字体回退会改变字宽，从而改变换行位置与行数（行距因子 1.2 本身通常稳定）。
2. 平台若使用 PowerPoint 或其他渲染器，行距因子也按 1.2 左右验证过（本机 COM/PDF 路径）；
   但字体替换差异仍在。
3. `pdffonts` 不存在时字体替换检查跳过，仅保留 `render_issues` 记录；部署环境应安装 poppler-utils
   并重跑同一 A30 校准。
4. 校准只覆盖 14/18/20/24pt 与当前 mock 模板；其他字号/行距倍数/多栏布局未逐项实测。
