# paper-to-academic-ppt — 论文转学术 PPT Skill

把论文从连续叙述重写为"一页一主张、主张背后挂证据、模板里排得下讲得通"的页级演示。
主线提取交给模型，证据绑定与 PPTX 生成交给脚本。

## 核心特性

- **主线非段落搬运**：大纲强制 `research_question/method/key_results/conclusion/limitations`，非摘要贴页。
- **证据绑定**：每页 evidence 指向论文图/表/章节，`outline-check` 核验引用真实存在、数字/单位逐字一致。
- **可编辑 + 可渲染**：`build-pptx` 用模板生成可编辑 PPTX，`render` 用 LibreOffice 导出 PDF/PNG。
- **备注与页面分离**：speaker_note 写过渡/强调/被问补充，不重复页面文字。

## 目录

```
SKILL.md                       工作流与硬约束
scripts/ppt_pipeline.py        parse-pdf / outline-check / build-pptx / render / assemble
templates/outline.json         页级大纲模板（主线+每页主张+证据+备注）
references/ppt_rules.md        主线/页结构/证据/备注/模板/渲染规则
examples/minimal_example.md    最小调用示例（示意）
```

## 依赖

- Python：`python-pptx`（生成 PPTX）。
- 系统工具：`pdftotext`/`pdfinfo`（正文抽取）、`soffice`/LibreOffice（PDF 渲染）、`pdftoppm`（PNG 预览）。
- 运行时由 environment/resources.yaml 提供：`pdf-text-tool`、`office-renderer`、`pdf-render-tool`、`ocr-tool`、`font-discovery`。

## 调用方式

Agent 按 `SKILL.md` 的 Phase 执行：parse-pdf → 写主线大纲 → outline-check → build-pptx → render → assemble。

## 适用与限制

- **适用**：论文 → 学术汇报 PPT（主线重写 + 证据回溯 + 模板合规）。
- **不适用**：论文精读结论生成、科研绘图美化、写作润色（题面明确排除）。
- **限制**：数字/单位逐字保留，不自行改数值；模板占位符不足时追加文本框并记录偏差。
