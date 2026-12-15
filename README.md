# Academic PPT Template & Layout Adaptation — Skill

把论文/研究材料适配进**指定 PowerPoint 模板**，产出真正继承母版、版式与主题的可编辑演示，
并保留逐页证据映射与可复核的导出记录。

- 入口：`SKILL.md`（Agent 读取并执行）
- 脚本：`scripts/`（解析、模板审计、装配、改编、渲染、整册检查、证据核验、契约校验）
- 规则：`references/`（数据模式、适配规则、内容主线、异常码）
- 示例：`examples/`（最小 outline、调用说明、合成 A/B 对照）

## 快速开始

```bash
# 1) 材料与模板能力
python scripts/parse_materials.py --input paper.pdf --out work/materials_index.json \
  --fulltext work/materials_fulltext.txt
python scripts/inspect_template.py --template template.pptx --out work/manifest.json
python scripts/extract_figures.py --pdf paper.pdf --outdir work/figures \
  --index work/figures_index.json

# 2) 写 work/outline.json（见 references/output-schema.md §2），然后装配
python scripts/build_deck.py --outline work/outline.json --template template.pptx \
  --out output/deck.pptx --max-slides 10 --report work/build_report.json

# 3) 渲染 + 整册审计 + 证据核验
python scripts/render_preview.py --pptx output/deck.pptx --outdir output/previews
python scripts/check_deck.py output/deck.pptx --out work/check_report.json \
  --template template.pptx --pdf output/previews/deck.pdf
python scripts/verify_evidence.py --outline work/outline.json \
  --fulltext work/materials_fulltext.txt --out work/evidence_report.json
python scripts/check_result.py --result output/result.json --case case.json
# 或一条命令：
python scripts/final_check.py --deck output/deck.pptx --template template.pptx \
  --pdf output/previews/deck.pdf --previews output/previews \
  --outline work/outline.json --fulltext work/materials_fulltext.txt \
  --result output/result.json --case case.json
```

## 与"直接把论文粘进模板"的差别

| 问题 | 常见做法 | 本 Skill |
|-|-|-|
| 模板没真正套用 | 复制现有页或用默认版式 | `safe_add_slide(layout)` 克隆真实版式；`layout_usage` 逐页对账 |
| 文字溢出 | 把字号压到 8–10pt | 容量阶梯：裁剪→缩字号（有地板）→拆页；地板以下直接报错 |
| 图片变形 | 拉伸填满 | 占位符 center-crop；自由区域原生纵横比；偏差 >3% 报错 |
| 字体/颜色失控 | 硬编码字体与 RGB | 零硬编码；只写字号并记录；对比度不足用主题色修复 |
| 证据缺失 | 页面与原文脱节 | 每页 locator + 逐字 quote；`verify_evidence.py` 机器核验数字与图号 |
| 只改前三页 | 其余页仍是旧模板 | 整册 `check_deck.py` 扫描；改编模式给出未改动页的保留证明 |
| 导出不可复核 | 只交 pptx | PDF + 逐页 PNG + contact sheet + 字体嵌入记录 |

## 依赖

- Python ≥3.9，`python-pptx >= 1.0`（1.0.2 实测）、`Pillow`、`lxml`
- PDF：PyMuPDF（首选）或 Poppler（`pdftotext`/`pdftoppm`/`pdffonts`）
- 渲染：LibreOffice（`soffice`）；缺失时脚本退出码 3 并记录 `render_gap`

安装：`python -m pip install python-pptx Pillow lxml pymupdf`

## 测试

`local_tests/ppt710/`（不在提交包内）包含合成论文、合成模板与一条端到端用例：

```bash
python local_tests/ppt710/make_fixtures.py
python local_tests/ppt710/make_baseline.py
# 然后按上面的快速开始跑一遍；check_deck.py 对 baseline 报 6 error/20 warning，
# 对本 Skill 产物报 0 error/0 warning（合成对照，非平台评测）。
```

## 限制

- 不替代内容判断：研究问题、取舍、页序由 Agent 负责；脚本只保证装得下、对得齐、可复核。
- 文本高度是估算，最终以 PDF 渲染为准；估算与渲染不一致时以渲染为准。
- 图裁剪是候选，必须目检；低置信度裁图在 `uncertainty` 标注。
- 无 LibreOffice 时无法验证导出效果，只能如实报告 `render_gap`。
- 模板本身缺版式/占位符时用文本框补偿，并记录 `adaptation`；不伪称继承了不存在的样式。

## 版本与维护

- 版本：1.0.0（2026-12-15）
- 变更记录：见 `SUBMISSION.md` 的"好效果"与 `change_records` 约定
- 维护：新增模板只需重跑 `inspect_template.py`；新增页型在 `build_deck.py` 的
  `normalize_role` 与 `references/adaptation-rules.md` 的映射表中登记。
