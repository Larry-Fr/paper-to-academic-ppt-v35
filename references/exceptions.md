# 模板、裁图、异常分流与终检指南

## 一、模板适配、中文字体与起始 Deck

1. **模板占位符**：优先使用模板 `title`/`body`/`subtitle`/`picture` 占位符，不覆盖母版与主题色；长标题压成短语放 `title`，完整表述放 `subtitle` 或 `notes`。
2. **中文字体**：调用 `build_pptx.py --cjk-font "Noto Sans CJK SC"` 为含中文 run 设 `a:ea` 东亚字体；缺失时用 `fc-list :lang=zh` 选替代（如 `Noto Serif CJK SC` / `WenQuanYi`）并写入 `change_records`。
3. **起始 Deck（`--starting-deck`）**：保留原页并在其后追加新页；`--max-slides`、`result.slide_count` 按总页数计算，`evidence_map.slide` 自动加 `slide_offset`，原页生成 `preserved=true` 条目。直接修改原页时将 `before/after` 记入 `change_records`。

## 二、PDF 裁图口径

- `extract_figures.py` 的 `bbox: [x0, y0, x1, y1]` 使用 PDF point（1/72 英寸，原点左上角，y 向下，与 `pdftotext -bbox` 一致）。
- `--auto` 对 `Fig.` 默认裁题注上方，对 `Table` 默认裁题注下方（近空白再回退上方），标 `needs_review: true`，**必须对照原页 PNG 复核**后再写入 `image_path`。

## 三、异常分流表

| 情况 | 处理 | `status` |
|---|---|---|
| PDF 加密 / 不可读 / 扫描页 | 记录页数与原因；调用环境 OCR，公式标 `derived` 未数值化 | `partial` / `failed` |
| 缺原始 PDF（无 `--paper-pdf` 与 `source_paper`） | `finish.py` 报 error，不允许无条件 `success` | `partial` |
| 图无法提取 / `--auto` 过裁 | 保留图号+题注+页码写占位，或改 `--manifest` 手动 bbox | `partial`（未提取时） |
| 模板版式缺失（安全回退 vs 缺占位符） | 含标题+正文的相近版式记 `warn`；缺占位符丢内容记 `error` | `warn` 不降级 / `error`→`partial` |
| 图片越界 / 重叠 / 渲染丢字 | 调整 `placement`（`side`/`full`）或缩短要点，最多重跑 1~2 轮 | 修复后 `success`，超限→`partial` |
| `soffice` 渲染不可用 | 仍交付可编辑 `slides.pptx`，`rendering.checked=false`，写明无渲染预览 | `partial` |
| 百分比差值语义不清 | 回原文核对相对百分比 vs 绝对百分点，写明比较对象 | 修正后继续 |

## 四、交付前终检（10 项全绿）

1. 页序体现“问题 → 方法 → 证据 → 限制 → 结论”，一页一个 `claim`，无段落切块。
2. 引用的 `Fig.`/`Table` 全部存在于论文清单（`finish.py` 0 个引用 error）。
3. 关键图/表已真实裁剪插入，示意图未标成 `experimental_result`。
4. 多图/多页已拆 `evidence.items[]`，`verbatim_anchor` 逐字校验通过。
5. 数字、单位、方法名、比较对象与原文一致；差值未混淆相对 `%` 与绝对百分点。
6. `slides.pptx` 保留母版可编辑；`layout_checks.violations=[]`。
7. `preview/preview.pdf` 与 `preview/slide-*.png` 页数一致，`render.text_check.issue_count=0`，且人工抽看无溢出/方框。
8. 原始论文 PDF 已进入 `sources` 与 `source_artifacts`。
9. `result.json` 含 `case_id` 与全部 `output_contract` 字段，无法派生字段如实置 `null`。
10. `/app/output` 含 `slides.pptx`、`preview/`、`result.json`、`evidence_map.json`、`change_log.json`、`layout_report.json`，无任何密钥/凭证。
