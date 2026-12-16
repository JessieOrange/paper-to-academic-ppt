# 最小调用示例（示意，非正式案例结果）

## 1. 输入（示意）

一篇演示论文 PDF（6 页：摘要/引言/方法/结果/表格/结论），任务要求做 5 页以内的学术汇报。

## 2. 调用

```bash
# 1) 抽取论文正文与图表引用
python scripts/ppt_pipeline.py parse-pdf --pdf demo_paper.pdf --out paper_text.json
# 2) 模型读 paper_text.json 写页级大纲（主线+每页主张+证据+备注）
#    写入 pages.json（模板见 templates/outline.json）
# 3) 核验大纲（证据真实存在、数字逐字一致）
python scripts/ppt_pipeline.py outline-check --outline pages.json --paper paper_text.json
# 4) 生成可编辑 PPTX + 渲染预览
python scripts/ppt_pipeline.py build-pptx --outline pages.json --out deck.pptx
python scripts/ppt_pipeline.py render --deck deck.pptx --outdir slides/
# 5) 组装结果
python scripts/ppt_pipeline.py assemble --case-id demo --outline pages.json --check check.json --deck deck.pptx --out ./output
```

## 3. 示意输出（标为示例）

`parse-pdf` 对 6 页演示 PDF 识别出 2 图 1 表；`outline-check` 对含标题页+方法页+结果页+结论页的大纲返回 `clean=true`（标题页豁免证据）；`build-pptx` 生成 4 页 `deck.pptx`；`render` 导出 `demo.pdf` + 逐页 PNG。

**注意**：以上为示意，用于说明接口与完整流程，不代表任何正式案例结果。
