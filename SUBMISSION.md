# 论文转学术 PPT（paper-to-academic-ppt）— 参赛 Skill 说明

## 一、好任务（解决什么真实问题）

- **真实痛点**：科研人员将长篇学术论文转化为组会、答辩或学术报告 PPT 时，最耗时的工作不是排版，而是**提炼叙事主线、跨页对齐图表与数据证据、并确保最终演示文件可编辑、不截断、可回溯**。
- **基础 Agent 的常见短板**：无 Skill 的大模型直接生成 PPT 时，常见以下失误：
  1. 按论文段落顺序切块搬运，缺乏“问题 → 方法 → 证据 → 限制 → 结论”的学术叙事主线；
  2. 引用不存在的图/表号，或把某页的结论误挂到另一页的图件上；
  3. 遇到双栏文本断词、Unicode 数学符号、模板占位符差异或图片排版重叠时，静默跳过或编造状态。
- **核心交付目标**：将输入论文与模板转化为**主线清晰、一页一主张、每页可回溯至论文物理页与原文锚点、保留模板母版可编辑且经真实渲染复核**的 `slides.pptx` 与结构化契约 `result.json` / `evidence_map.json`。

## 二、好作品（方案、流程与适用边界）

- **核心设计思路（轻量化外骨骼 + 双保险校验）**：
  - **预算守恒与单一来源**：在 64 次请求 / 900 秒官方预算内，让大模型专注提炼结构与撰写紧凑的 `deck_plan.json`；所有图号清单抽取、PPTX 生成、版面几何检查、渲染导出与 `result.json` / `evidence_map.json` 组装均由确定性 Python 脚本完成。
  - **脚本硬审计 + 语义复核**：`finish.py` 与 `build_pptx.py` 自动拦截不存在的图/表引用、错页或编造的原文锚点、图片越界/遮挡及渲染后丢字；语义复核聚焦主体归属、比较方向（如相对百分比 vs 绝对百分点）与限定条件。
- **文件分工（9 文件精简外骨骼结构，降低评测模型读文档消耗）**：
  - `SKILL.md`：触发条件、预算节点（300s / 600s / 780s）与 4 步核心执行流（已去重精简，减少无效上下文占用）。
  - `FORMAT.md`：`output_contract` 解析口径、`result.json` 与 `evidence_map.json`（schema 1.1）规范、以及最小虚构示意样例。
  - `references/exceptions.md`：模板适配、中文字体、起始 deck、裁图坐标、异常分流表与 10 项终检清单。
  - `templates/deck_plan_schema.json`：`deck_plan.json` JSON Schema 定义。
  - `scripts/extract_figures.py`：PDF 整页渲染、按 manifest 按需单页复用裁剪、以及区分图（题注上方）与表（题注下方）的候选裁剪。
  - `scripts/build_pptx.py`：保留母版/版式生成可编辑 `slides.pptx`，动态避让标题、多图分槽缩放、调用 LibreOffice + `pdftoppm` 导出预览并核对渲染文本完整性。
  - `scripts/finish.py`：规范化图/表编号变体（`Fig.` / `Figure` / `Tab.` / 范围 / 附录编号），逐页校验 `verbatim_anchor`，生成 `evidence_map.json` 与 `result.json`。
  - `SUBMISSION.md` & `GITHUB_URL.txt`：作品说明与公开仓库链接。
- **依赖与运行方式**：
  - Python 3.9+（核心审计 `finish.py` 仅依赖标准库；构建/裁图需 `python-pptx`、`Pillow`、LibreOffice `soffice`、`pdftoppm`、`pdftotext`）。
  - 核心顺序：`extract_figures.py` → Agent 生成 `deck_plan.json` → `build_pptx.py` → `finish.py`。
- **适用范围与已知限制**：
  - 适用于学术论文/技术报告 PDF（含提供模板 `.pptx` 或起始 deck 追加页场景）。
  - 扫描件/公式以渲染裁剪图片（`kind=derived`）保留，不强行文本化或猜测数值；工具缺失或校验出现错误时诚实降级 `status=partial` 并写入 `limits` / `uncertainty`。

## 三、好效果（本地复盘与回归验证）

- **版本迭代说明（基于 Attempt 130345 官方 65 分复盘改进）**：
  - 针对 `paper-to-academic-ppt` v3.2（Attempt 130345）代码审计中发现的工程问题进行了定向修复，未堆砌冗余规则：
    1. 修复 `finish.py` / `build_pptx.py` 图表编号解析仅匹配简单整数的问题，统一规范化 `Figure` / `Fig.` / `Tab.` / `Figs. 1-3` 范围及 `S1`/`A1` 附录与子图编号；
    2. 修复 `SKILL.md` 中 `pdftotext -layout` 导致双栏论文锚点被打断的问题，并在 `finish.py` 增强 Unicode 负号与断词空白规范化；
    3. 修复 `build_pptx.py` 中子进程未显式指定 UTF-8 编码、含标题+正文版式安全回退被误判为 `error` 降级、多图与图片占位符冲突、以及长标题与图区重叠问题；
    4. 修复 `extract_figures.py` 漏匹配带冒号题注（`Figure 1:`、`Table 2:`）及表格误裁题注上方的问题，并支持 `--manifest` 复用已有渲染页与按需单页渲染。
    5. **外骨骼文档瘦身**：将提交包从 16 个文件精简至 9 个文件，`SKILL.md` 去重压缩至 81 行，合并零碎文档为 `FORMAT.md` + `references/exceptions.md`，消除重复规则并减少评测模型读文档请求消耗。
    6. **v3.5 运行期硬伤修复（基于 Attempt 157342 62 分与多篇真实文献实测复盘）**：① 修复 `build_pptx.py` 缺省 `image_path` 触发 `Image.open(None)` 崩溃并兼容 `path` / `figures/<path>`；② 禁用会裁切宽图的 `ph.insert_picture` 统一走 `fit_box` 等比贴图，并兼容底部标题版式（如 `Picture with Caption`）；③ `rendered_text_issues` 去掉 `-layout` 且忽略大小写，并在 `finish.py` 中保留已生成的预览文件路径；④ 全链路补齐中文 `图 1`/`表 1` 与无空格 `Fig.1`/`Tab.1` 识别、`safe_name` 防重名覆盖、跨字段 `canonical_ref` 去重、扫描件空文本层（`"\f\f"`）识别以及异构 `output_contract` 自动解包。
- **本地回归测试结果（注：以下为本地单元测试与真实库端到端校验结果，非官方隐藏案例成绩）**：
  - 标准库回归测试（`tests/test_skill_scripts.py`）：**19/19 项全部通过（`0.504s`, `OK`）**；
  - 真实 `python-pptx` + `Pillow` 端到端实跑校验（含无 `image_path` 表格占位、`Picture with Caption` 底部标题宽图、`Figure 1` 与 `图 1` 跨字段合并）：**3 页构建成功、0 版面重叠、0 图片裁切、0 重复映射**；
  - 提交包合规体检（`check_submission.py`）：通过（UTF-8 纯文本、无二进制文件、无凭证、9/50 文件）。
