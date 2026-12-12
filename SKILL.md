---
name: paper-to-academic-ppt
description: >-
  Convert a research paper or scientific material into an editable academic
  presentation (.pptx) with a real narrative main line, one page-level claim
  per slide, figure/table evidence mapping back to the paper, separate speaker
  notes, and rendered PDF/PNG previews. Trigger when the user asks to turn a
  paper into slides — "论文转PPT", "学术汇报", "make slides from this paper",
  "academic presentation", "organize this paper into a deck", "讲稿", "把这篇
  论文做成幻灯片" — or when /input/case.json plus a paper PDF are present in a
  slide-generation task.
---

# paper-to-academic-ppt — 论文转学术 PPT

把论文结构重写为**可讲、可核验、可编辑、可复核渲染**的学术 PPT（输出至 `/app/output`，中间产物放 `/app/work`）。
优先级：**实际 `/input/case.json` 与论文原件 > 本 Skill 约定 > 任何假设**；`case.json` 声明的 `output_contract` 字段必须逐一出现在 `result.json`。

## 核心原则与预算红线

- **预算定额**：64 次请求 / 900 秒。**300s** 前完成论文提取与首版 `deck_plan.json`，**600s** 前完成首次构建渲染，**780s** 冻结内容并留足 120s 校验交付。
- **预算守恒与单一来源**：模型只产出紧凑的 `deck_plan.json`；`slides.pptx`、`result.json`、`evidence_map.json` 全部由脚本机械生成，严禁模型手写 `result.json` 或重算脚本字段。
- **前置能力复用**：若环境已提供专用 PDF 解析 Skill，优先复用其底层解析结果；细节契约按需读取 `FORMAT.md`、`templates/deck_plan_schema.json` 与 `references/exceptions.md`。

## Step 1 — 读输入与提取论文

1. **交付要求**：读取 `/input/case.json`（`case_id`、材料与模板路径、受众/时长/页数上限、`output_contract`）与 `/input/task.md`；若提供模板或起始 `.pptx`，记录可用版式（layout）名与占位符。提取论文文本与外部真实页数，产出 `/app/work/paper_structure.md`（章节树 + 图/表清单 + 关键事实与页码）及 `/app/work/figures/*.png`：
   ```bash
   # 双栏论文切勿加 -layout，否则左右栏拼行会打断原文锚点
   pdftotext paper.pdf /app/work/paper_text.txt
   pdfinfo paper.pdf | grep Pages
   # 裁图：render-only -> 目测写 figures.json -> --manifest（自动复用已渲染页并按需单页渲染）
   python3 "$SKILL_DIR/scripts/extract_figures.py" --pdf paper.pdf --out /app/work/figures --render-only
   python3 "$SKILL_DIR/scripts/extract_figures.py" --pdf paper.pdf --out /app/work/figures --manifest /app/work/figures.json
   ```
2. **事实边界**：图/表清单与页码以 PDF 文本及 `pdfinfo`/PyMuPDF 外部真值为准；必须区分 `experimental_result`（实验数据）与 `schematic`（示意图）。**公式严禁用文本工具硬抠**，从渲染页裁图贴入并标 `kind=derived`（未数值化）。
3. **异常处理**：无手动 `bbox` 时可用 `--auto` 生成候选（标 `needs_review`，**必须对照原页 PNG 复核**，近空白候选直接标 `failed`）；PDF 加密/扫描页不可读时调用环境 OCR 或降级 `partial`，严禁猜数。

## Step 2 — 提炼主线与设计 `deck_plan.json`（按需读 `FORMAT.md` 与 `templates/deck_plan_schema.json`）

1. **交付要求**：按“**问题 → 核心做法 → 关键证据 → 结果 → 限制与结论**”组织页序，每页 1 句 `claim`、要点 ≤4 条且简短，讲稿 `notes` 80–150 字（过渡 + 重点 + 追问应对，不复读页面）；插图路径写 `figures[].image_path`（如 `"figures/Fig_1.png"`）。先列“核心贡献 → 必需机制 → 支撑证据 → 页码”覆盖清单，受页数限制省略的机制写入 `uncertainty`。每页填 `evidence`（多图/多页**必须**拆 `evidence.items[]`）。
2. **事实边界**：严禁按段落顺序搬运；严禁引用不存在的 `Fig.`/`Table` 编号；严禁把示意图当实验数据、把他人工作当本文结果；`verbatim_anchor` 必须逐字出自论文；差值必须写明比较对象及“相对百分比”或“绝对百分点”（如不得把 `82.1−75.1=7.0` 写成 `+7.0%`）。
3. **异常处理**：找不到明确页码或原文证据冲突时保留 `null` 并写入 `uncertainty`，不得为凑字段编造取值。

## Step 3 — 构建可编辑 PPTX 与渲染预览

1. **交付要求**：调用 `scripts/build_pptx.py` 生成 `slides.pptx`、导出 `preview/preview.pdf` 与 `preview/slide-*.png`，并写入 `layout_report.json`：
   ```bash
   SKILL_DIR="$(dirname "$(readlink -f /skills/weekly-skill/SKILL.md 2>/dev/null || echo /skills/weekly-skill/SKILL.md)")"
   python3 "$SKILL_DIR/scripts/build_pptx.py" \
     --deck-plan /app/work/deck_plan.json \
     --template <template.pptx 或省略> \
     --starting-deck <已有起始 deck.pptx 或省略> \
     --max-slides <case.json 页数上限> \
     --cjk-font "Noto Sans CJK SC" \
     --out /app/output
   ```
2. **事实边界**：`--max-slides` 指**最终总页数**（含起始 deck 原页）；不覆盖模板母版配色与页脚；竖长图（高/宽 >1.6）自动用 `full`（图上文下），其余默认 `side`（正文左/图右）。
3. **异常处理**：回退到含标题与正文的相近版式记 `warn` 不降级；仅缺标题/正文占位符导致丢内容时记 `error` 并降级 `partial`。若 `layout_checks.violations` 非空或 `render.text_check.issue_count > 0`（渲染丢字），缩短文本或改 `placement` 后重跑（最多 1~2 轮）；`soffice` 不可用时仍交付可编辑 `slides.pptx`，标 `partial` 并写明“无渲染预览”。

## Step 4 — 机械生成 `result.json` 与双保险复核

1. **交付要求**：调用 `scripts/finish.py` 绑定 `output_contract`（只传从 `case.json["output_contract"]` 导出的子对象，勿传整份 `case.json`），生成 `result.json`、`evidence_map.json`、`change_log.json` 与 `finish_report.json`：
   ```bash
   python3 "$SKILL_DIR/scripts/finish.py" \
     --deck-plan /app/work/deck_plan.json \
     --paper-pdf <case.json 原始论文 PDF> \
     --paper-text /app/work/paper_text.txt \
     --page-count <外部真实页数> \
     --layout-report /app/output/layout_report.json \
     --case-id <case.json 的 case_id> \
     --output-contract <导出的 output_contract.json 或省略> \
     --out /app/output
   ```
   根据 `stdout` 返回的 `error_count` 与 `errors` 定向修复（最多 1~2 轮），并执行一轮**语义复核**（逐页核对主体对象、对照组、比较方向、限定条件）及 PNG 抽检。
2. **事实边界**：无法从运行产物派生的契约字段由脚本置 `null` 并写 `_contract_note`，严禁模型补造；原始 PDF 必须进入 `sources` 与 `source_artifacts`。
3. **异常处理**：超限修复轮次或接近 780s 节点仍未消除的错误，保留当前最佳产物、`status=partial` 如实写入 `limits` 与 `uncertainty` 后立即交付；其余异常详查 `references/exceptions.md`。
