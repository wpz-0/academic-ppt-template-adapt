# 最小可复现实验

以下全部是合成示例。目录为技能根，使用空的 demo、work、out 路径。按 [环境说明](../references/rules.md) 安装依赖和导出引擎。

```bash
python -B examples/make_demo_inputs.py --out demo
python -B scripts/sources.py demo work
python -B scripts/inspect_case.py --input-dir demo --template demo/template.pptx --out work
python -B scripts/run_pipeline.py --template demo/template.pptx --plan demo-plan.json --case demo/case.json --work work --out out
python -B examples/regression.py out work
```

输入包括 5 页模拟论文 source.pdf、3 页旧稿 start.pptx、带母版及 11 个版式的 template.pptx、panel.png、case.json。demo-plan.json 由示例生成器写在 demo 的上一级，便于与源文件分开。真实调用由 Agent 根据材料制定计划。

示意输出（仅节选），成功运行须打开 out/deck.pptx、deck.pdf、overview.png 和 png 下的逐页文件复核。

```json
{"case_id":"example-only","status":"complete","page_count":6,"pptx":"deck.pptx","pdf":"deck.pdf","audit":"audit.json","unfilled_contract_fields":[]}
```

对照方法保持原文、原稿、模板与导出件固定。在临时副本中仅改变引用页、版式选择、讲稿、原生数据、图号、原稿去向、时长、页内数字或 PDF 可用性，逐一断言审计能否指出对应错误。示例第 3 页的原句在全文中存在；错指第 2 页时全文匹配仍成立，分页核对必须拦截。运行结果只反映该示例及测试条件。

## 3.0 复核

运行 `python -B examples/precision_test.py out work`。在临时副本中保留图表缓存，只改工作簿单元格。预期出现 embedded workbook differs，原稿和输出应保持不变。此测试还检查相近图号、行号展开和越界拒绝。需安装 requirements.txt 中的 openpyxl。
