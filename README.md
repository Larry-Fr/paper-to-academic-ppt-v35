# paper-to-academic-ppt (v3.5)

Bohrium Playground Challenge `ppt-c7b80f0d` — **论文转学术 PPT** 参赛 Skill（轻量化外骨骼架构）。

## 目录结构

- `SKILL.md`：触发条件、预算红线与 4 步核心工作流（77 行）
- `FORMAT.md`：`output_contract`、`result.json`、`evidence_map.json`（schema 1.1）规范与最小虚构示例
- `SUBMISSION.md`：好任务 / 好作品 / 好效果说明
- `GITHUB_URL.txt`：公开仓库链接
- `references/exceptions.md`：模板、中文字体、起始 deck、裁图与异常分流指南
- `templates/deck_plan_schema.json`：`deck_plan.json` Schema
- `scripts/extract_figures.py`：PDF 渲染与图表裁剪（支持中英文图/表题注与按需单页复用）
- `scripts/build_pptx.py`：可编辑 PPTX 构建、等比防裁切贴图、底部标题兼容与渲染复核
- `scripts/finish.py`：确定性 `result.json` / `evidence_map.json` 生成与外部分母硬校验
