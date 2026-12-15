# 最小调用示例

本页的输入、命令和输出**全部是示例**，用来说明接口和完整流程，不是平台测评案例，也不是测评结果。

## 1. 生成示例输入

```bash
python examples/make_demo_inputs.py --out demo_inputs
```

得到一个带母版装饰、主题色、11 个版式和 2 张示例页的模板 `template.pptx`、两张示例图和一份示例计划 `content_plan.json`。

## 2. 运行

```bash
python scripts/inspect_case.py --input-dir demo_inputs --out demo_work --template demo_inputs/template.pptx
python scripts/run_pipeline.py --template demo_inputs/template.pptx \
    --plan demo_inputs/content_plan.json --out demo_output --work demo_work
```

不想手写 JSON 时，可以先写行式大纲再转换（格式见 [../references/outline-format.md](../references/outline-format.md)）：

```bash
python scripts/make_plan.py outline.txt --out content_plan.json
```

## 3. 示例输出

在开发机上的一次实际运行（Windows，导出引擎为 PowerPoint；评测环境通常为 LibreOffice）。下面这段输出来自一份 8 页的大纲，内容与数字均为示意：

```text
RESULT COMPLETE case=outline-test slides=8 pptx=True pdf=True png=8 checks=warn (89s)
```

目录内容：

```text
demo_output/
  deck.pptx              可编辑演示文稿（8 页，全部绑定模板版式）
  deck.pdf               导出件
  png/slide-001..008.png 逐页渲染图
  contact/contact-01.png 整册缩略总览（每张 6 页，8 页为 2 张）
  content_plan.json      本次使用的计划
  checks.json            核验结果（通过项、警告、失败项）
  build_report.json      每页使用的版式、字号、图片、标记
  changelog.json         逐页版式变更记录（拆分标题、下调字号、字体回退、矢量图转位图等）
  export_report.json     导出引擎、页数一致性、字体比对
  result.json            结构化结果：状态、输入输出、逐页证据映射、不确定性、变更记录
```

`result.json` 片段（节选，数值仅为示例）：

```json
{
  "case_id": "outline-test",
  "status": "complete",
  "pptx": "deck.pptx",
  "pdf": "deck.pdf",
  "page_count": 8,
  "evidence_map": [
    {"slide": 4, "claim": "Accuracy improves with self-checking layouts",
     "evidence": [{"claim": "illustrative curve", "source": "demo_inputs/fig1.png",
                   "quote": null, "confidence": "locator-only"}]}
  ],
  "checks": {"status": "warn", "failures": []},
  "render": {"engine": "powerpoint", "pptx_slides": 8, "pdf_pages": 8, "png_count": 8,
             "page_count_consistent": true}
}
```

在真实任务中，`template.pptx` 换成案例指定的模板或起始稿，`content_plan.json` 换成你根据论文与约束写出的计划，`--case` 指向 `/input/case.json`，`--source-text` 指向提取出的分页文本。
