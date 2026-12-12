# 输出契约与证据映射规范（FORMAT）

`/app/output/result.json` 必须同时包含 `case_id`、`case.json` 中 `output_contract`（或 `result_schema` / `expected_output` / `contract`）声明的**全部顶层字段**，以及状态、来源、不确定性与变更记录。

---

## 一、`output_contract` 解析口径

`finish.py --output-contract` 只传从 `case.json` 提取的子对象，脚本自动兼容以下 4 种形态：

```jsonc
{ "fields": ["deck_title", "slides", "evidence_map"] }
{ "fields": [{"name": "deck"}, {"name": "slides"}] }
{ "fields": {"slides": "array", "render": "object"} }
{ "deck_title": "", "slide_count": 0 }
```

- `deck`、`slides`、`render`、`evidence_map` 等均由脚本从 `deck_plan.json` 与运行产物派生。
- 确实无法派生的契约字段由脚本置 `null` 并在 `_contract_note` 明示，模型不得为凑字段伪造取值。

## 二、`result.json` 核心结构与状态语义

```jsonc
{
  "case_id": "string",
  "status": "success | partial | failed",
  "status_detail": "一句话状态说明；partial 需写明局限",
  "deck": { "title": "...", "audience": "...", "time_minutes": 12, "max_slides": 10, "slide_count_actual": 8, "slides": [] },
  "evidence_map": { "schema_version": "1.1", "entries": [] },
  "deliverables": {
    "pptx": "slides.pptx", "pdf_preview": "preview/preview.pdf", "png_previews": ["preview/slide-01.png"],
    "evidence_map": "evidence_map.json", "change_log": "change_log.json", "layout_report": "layout_report.json"
  },
  "template": { "file": "template.pptx 或 null", "master": "...", "font_notes": "..." },
  "rendering": { "renderer": "...", "versions": {}, "command": "...", "page_counts": {"pptx": 8, "pdf": 8, "png": 8}, "text_check": {"checked": true, "issue_count": 0, "issues": []}, "checked": true, "warnings": [] },
  "sources": ["paper.pdf", "deck_plan.json", "paper_text.txt"],
  "source_artifacts": [{ "role": "original_paper", "path": "paper.pdf", "sha256": "...", "bytes": 0 }],
  "uncertainty": [{ "item": "...", "reason": "...", "impact": "..." }],
  "change_records": [{ "at": "...", "what": "...", "why": "...", "before": "...", "after": "..." }],
  "limits": []
}
```

- `status` 仅接受 `success` / `partial` / `failed`（禁止 `complete` / `stuck`）。
- `rendering.checked: true` 仅在真实运行渲染且 `text_check.issue_count == 0`、页数三方一致时成立；渲染失败时 `pdf_preview=null`、`png_previews=[]`。

## 三、`evidence_map.json`（schema 1.1）与多图/多页规则

- **图号规范**：引用的 `Fig. N` / `Table N`（支持 `Figure`、`Tab.`、范围及 `S1`/`A1` 附录与子图编号）必须属于 Phase 1 提取的论文清单。
- **数据类型**：`experimental_result`（实验/仿真数据）| `schematic`（原理/流程示意图）| `quoted_statement`（原文论断）| `derived`（图片公式或派生结论）。
- **多图/多页必须拆 `evidence.items[]`**：图件本体物理页 `page` 与页面主张锚点页 `claim_page` 分离；起始 deck 原页自动生成 `origin="starting_deck"`、`kind="preserved"`、`preserved=true` 条目：

```json
"evidence": {
  "figure_refs": ["Fig. 3"],
  "table_refs": ["Table 2"],
  "page_numbers": [5, 6],
  "verbatim_anchor": "页面主张的逐字原文锚点",
  "items": [
    {"paper_ref": "Fig. 3", "page": 5, "verbatim_anchor": "Fig. 3 题注原文", "kind": "schematic"},
    {"paper_ref": "Table 2", "page": 6, "verbatim_anchor": "Table 2 题注原文", "kind": "experimental_result"}
  ]
}
```

---

## 四、最小合法示例（⚠️ 虚构示意，非正式案例结果）

```jsonc
{
  "case_id": "demo-case-001",
  "deck": {
    "title": "示例论文汇报", "audience": "组会", "time_minutes": 12, "max_slides": 10,
    "main_line": "问题→方法→证据→结论", "source_paper": "/input/paper.pdf"
  },
  "slides": [
    {
      "index": 1, "layout": "Title Slide", "title": "示例论文汇报",
      "claim": "本文提出方法 M 解决任务 T 的效率瓶颈。",
      "notes": "开场点题：先说明现有方法在长序列下的延迟问题，再引出方法 M。", "evidence": {}
    },
    {
      "index": 2, "layout": "Title and Content", "title": "关键实验结果",
      "claim": "方法 M 在数据集 D 上把 F1 从 0.81 提高到 0.87（+0.06 绝对点）。",
      "bullets": ["数据集 D 上 F1 达 0.87（基线 Z 为 0.81）", "延迟由 24.0 ms 降至 11.5 ms"],
      "figures": [{"paper_ref": "Fig. 3", "page": 5, "kind": "experimental_result", "image_path": "figures/Fig_3.png"}],
      "notes": "指 Fig. 3 右侧第三组柱，强调长尾类别提升；若被问泛化性，说明仅测了数据集 D。",
      "evidence": {
        "source": "Section 3.2", "figure_refs": ["Fig. 3"], "page_numbers": [5],
        "verbatim_anchor": "F1 improves from 0.81 to 0.87 on dataset D.",
        "items": [{"paper_ref": "Fig. 3", "page": 5, "verbatim_anchor": "Fig. 3: Performance on D.", "kind": "experimental_result"}]
      }
    }
  ]
}
```
