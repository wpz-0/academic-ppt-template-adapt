# 最小调用示例（示意输出，不是正式案例结果）

本示例只说明接口与流程；`outline.example.json` 中的论文、数值与图号均为**示意**，
不得当作任何真实论文的结果引用。

## 输入

```text
/input/case.json          # case_id、材料路径、约束、output_contract
/input/template.pptx      # 目标模板（含母版/版式/主题）
/input/paper.pdf          # 源论文
```

## 调用

```bash
# 1) 材料与模板能力
python /skills/weekly-skill/scripts/parse_materials.py --input /input/paper.pdf \
  --out /app/work/materials_index.json --fulltext /app/work/materials_fulltext.txt
python /skills/weekly-skill/scripts/inspect_template.py --template /input/template.pptx \
  --out /app/work/manifest.json
python /skills/weekly-skill/scripts/extract_figures.py --pdf /input/paper.pdf \
  --outdir /app/work/figures --index /app/work/figures_index.json

# 2) 装配（Agent 先写 /app/work/outline.json）
python /skills/weekly-skill/scripts/build_deck.py --outline /app/work/outline.json \
  --template /input/template.pptx --out /app/output/deck.pptx \
  --max-slides 4 --report /app/work/build_report.json --footer "示例 · 2026"

# 3) 渲染与扫描
python /skills/weekly-skill/scripts/render_preview.py --pptx /app/output/deck.pptx \
  --outdir /app/output/previews --report /app/work/render_report.json
python /skills/weekly-skill/scripts/check_deck.py /app/output/deck.pptx \
  --out /app/work/check_report.json --template /input/template.pptx \
  --pdf /app/output/previews/deck.pdf --previews /app/output/previews

# 4) 证据与契约
python /skills/weekly-skill/scripts/verify_evidence.py --outline /app/work/outline.json \
  --fulltext /app/work/materials_fulltext.txt --out /app/work/evidence_report.json
python /skills/weekly-skill/scripts/check_result.py --result /app/output/result.json \
  --case /input/case.json
```

## 示意输出（节选，已标明为示例）

```json
{
  "status": "ok",
  "deck": "/app/output/deck.pptx",
  "slide_count": 4,
  "needs_split_slides": [],
  "warnings": []
}
```

```json
{
  "passed": true,
  "summary": {"errors": 0, "warnings": 0, "info": 2},
  "metrics": {"slides": 4, "runs": 23, "size_overrides": 0,
              "font_overrides": 0, "color_overrides": 0,
              "pictures": 2, "notes_missing": 0}
}
```

正式运行时，`result.json` 必须逐字段镜像 case.json 的 `output_contract`；
上面的数字只用于说明字段形状。
