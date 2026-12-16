---
name: paper-to-academic-ppt
description: >-
  论文转学术 PPT：从论文 PDF 提取主线（研究问题/方法/关键证据/结论/限制）形成页序可讲的叙事骨架，
  每页一个主张并挂证据（图/表/章节/数据），按模板生成可编辑 PPTX 与分离的演讲者备注，
  数字与单位逐字保留不重写，导出 PDF/PNG 预览，产出页级证据映射与 result.json。
---

# 论文转学术 PPT

把论文从"连续叙述"重写成"一页一主张、主张背后挂证据、模板里排得下讲得通"的页级演示。
核心不是把段落切成行，而是结构重写 + 证据绑定：每页内容可回溯到论文的图、表、章节或数据，
数字与单位逐字保留，成品可编辑、可放映、可复核。

## 何时使用

- 需要把一篇论文 / 研究材料组织成结构清楚、证据可追溯、可编辑的学术汇报 PPT。
- 输入提供：论文 PDF（或研究材料）+ 任务说明 + 输入约束 + 模板（若有）。
- 输出：可编辑 PPTX + 页级证据映射 + 演讲者备注 + PDF/PNG 预览 + result.json。

## 不做什么（硬约束）

1. **不按段落顺序搬运**：主线必须与论文自身贡献一致（问题→方法→证据→结论→限制），禁止把摘要/正文段落按序贴页。
2. **证据必须真实存在**：每页引用的图/表/章节必须来自论文，编号对得上，不引用不存在的图表。
3. **数字/单位/方法名/结论不重写**：逐字保留论文写法（含大小写、下标、单位、显著性），不把示意图当实验数据、不把他人结果当本文结果。
4. **模板约束优先**：用给定模板的占位符、字号层级、配色、页脚；不覆盖模板标题/页脚/配色。
5. **备注与页面内容分离**：演讲者备注写过渡、强调点、被问时的补充证据，不重复页面文字。
6. **不负责**：论文精读结论生成、科研绘图设计美化、学术写作润色（题面明确排除）。

## 工作流程（按顺序执行）

### Phase 0 — 读论文与模板

- 用 `pdftotext` / `pdf-text-tool` 读论文 PDF（**读真实文件，不凭标签猜内容**）。
- 记录页数、章节结构、图/表编号与所在页；模板（若有 PPTX）的母版、版式、占位符、配色、页脚规则。
- 识别异常：PDF 加密、公式为图片、图表无法提取、字体缺失。

```bash
python scripts/ppt_pipeline.py parse-pdf --pdf <论文.pdf> --out paper_text.json
```

### Phase 1 — 提取主线（语义判断，写进大纲）

从论文提取 `main_line`（模板见 `templates/outline.json`）：`research_question`（要解决的问题）、
`method`（核心做法）、`key_results`（关键证据，逐条对应图/表）、`conclusion`、`limitations`。
**区分主结论与支撑细节**，不把摘要原文当主线。

### Phase 2 — 设计页级结构（一页一主张）

每页写 `claim`（一句话主张）+ `bullets`（≤5 条可讲述短语）+ `evidence`（图/表/章节引用，含页码）+
`speaker_note`（过渡/强调/被问补充）。规则见 `references/ppt_rules.md`：
- 一页一个主张，控制信息密度；
- 长段落改写为短语，不删科学限定语；
- 图表编号与正文引用对齐，不张冠李戴。

### Phase 3 — 核验大纲（确定性）

```bash
python scripts/ppt_pipeline.py outline-check --outline pages.json --paper paper_text.json
```

脚本检查：主线要素齐全、每页有主张+证据、证据引用真实存在、页面数字/单位是否在论文正文逐字出现（疑似改写会告警）。**有 problem 必须修到 clean**。

### Phase 4 — 生成可编辑 PPTX + 导出

```bash
python scripts/ppt_pipeline.py build-pptx --outline pages.json --template <模板.pptx> --out deck.pptx
python scripts/ppt_pipeline.py render --deck deck.pptx --outdir slides/
```

`build-pptx` 用给定模板（无模板则用默认版式），填标题/正文占位符，写演讲者备注；
`render` 用 LibreOffice 导出 PDF + PNG 预览，核对字体/版面不崩坏。

### Phase 5 — 输出

`/app/output` 交付：`deck.pptx`（可编辑）、`slides/*.pdf + slide-*.png`（渲染预览）、`paper_text.json`（正文抽取）、`pages.json`（页级大纲=证据映射）、`result.json`（含 case_id、主结果、证据、状态、不确定性、修改记录）。

## 输入输出

- **输入**：`/input/case.json` + `task.md` + 论文 PDF + 模板（若有）。
- **输出**：`/app/output/deck.pptx` + `slides/` + `paper_text.json` + `pages.json` + `result.json`。

## 异常与边界（可靠体验）

| 异常 | 处置 |
| --- | --- |
| PDF 加密 / 无文本层 | 用 OCR（`ocr-tool`）或 `pdf-render-tool` 出图识别；仍不行则 `status=partial` 并说明 |
| 图表无法提取 / 公式为图片 | 记录"图 X 为图片，正文未提取"，按图注定位，不编造数值 |
| 模板占位符不足 | 用最接近版式，剩余内容追加文本框，记录偏差 |
| 字体缺失 | 用字体发现（`font-discovery`）找替换，导出后核对 PDF 是否崩版 |
| 页数超限 | 合并支撑性细节，保留主线必需页，记录取舍 |
| 数字疑似改写 | outline-check 告警，回原文核对后修正 |

## 自查清单（提交前）

- [ ] 主线 = 问题→方法→证据→结论→限制，非段落顺序搬运。
- [ ] 每页一个主张，每页有证据且引用真实存在。
- [ ] 数字/单位/方法名/结论逐字来自论文。
- [ ] 用了给定模板的占位符/配色/页脚，未覆盖。
- [ ] 演讲者备注与页面文字分离。
- [ ] PPTX 可编辑、PDF/PNG 预览可看、可复核。
