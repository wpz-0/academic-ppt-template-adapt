---
name: academic-ppt-template-adaptation
description: Adapt a paper or research material into a GIVEN PowerPoint template and produce a template-compliant, evidence-traceable academic deck. Audits the template's real capabilities (masters, layouts, placeholders, theme fonts/colors, size ladders, anomalies) into a manifest, maps each page role to a layout, assembles editable slides through real layout placeholders with a capacity ladder (trim, then shrink never below readability floors, then split), keeps images aspect-true, renders PDF/PNG previews, runs a whole-deck consistency scan (overflow, font floors, inheritance violations, image distortion, contrast, PDF fonts), machine-verifies that every slide claim and number is backed by the source, and returns a contract-complete result.json with page-level evidence. Use when a task provides a template pptx plus paper/material and audience/duration/slide-count constraints and asks for academic slides that truly inherit the template, or asks to adapt an existing deck into a specified format.
---

# 学术 PPT 模板与格式适配

目标：把研究材料适配进**指定模板**，产出真正继承母版/版式/主题的可编辑演示；
每页文字、数字、图号与源材料对得上；整册版式与导出结果可被他人按记录复跑并逐页核对。

判断（内容取舍、版式选择、修复决策）由 Agent 亲自完成；脚本负责解析、装配、扫描、核验。
全程在 `/app/work` 工作，最终产物进 `/app/output`。先读 `/input/case.json` 与 task.md，
**以真实文件为准，不按记忆或标签假设材料内容**。

## 0. 运行前判断（先做，90 秒内）

1. 读 `/input/case.json`、`task.md`，以及 `environment/resources.yaml`（若有）。
   记录：`case_id`、材料路径、模板路径、是否给出**起始 deck**、受众/时长/页数、
   语言、`output_contract`（dict 或 list，可能不存在）。
2. 判断模式：
   - 给了模板 + 材料，要求"生成/套用/适配" → **新建模式**（Step 5A）；
   - 给了起始 deck，要求"改编/保留原页/只改指定页" → **改编模式**（Step 5B）；
   - 两者都给时，按 task.md 的动词判断；说不清就在 `uncertainty` 记录并优先保留原页。
3. 探测工具（不假设已安装）：
   ```bash
   python -c "import pptx, PIL; print(pptx.__version__)"
   python -c "import fitz; print('pymupdf ok')" 2>/dev/null || echo "no pymupdf"
   which soffice libreoffice pdftoppm pdftotext 2>/dev/null
   ```
   缺 LibreOffice 时仍可交付 pptx，但 `render_preview.status` 必须写 `unavailable`。

## 1. 先落保底产出（任何失败都有交代）

立刻写 `/app/output/result.json`：`case_id` + 契约全部字段（dict 用键、list 用每项
`name`；无契约用 `references/output-schema.md` §3 默认字段）+ 每字段 `null` +
`null_reasons: {"字段": "Step N 产出"}` + `status: "running"`。之后每步只增强、不删字段。

## 2. 解析材料与模板能力（脚本，只读）

```bash
python /skills/weekly-skill/scripts/parse_materials.py --input <材料文件或目录> \
  --out /app/work/materials_index.json --fulltext /app/work/materials_fulltext.txt
python /skills/weekly-skill/scripts/inspect_template.py --template <模板.pptx> \
  --out /app/work/manifest.json
python /skills/weekly-skill/scripts/extract_figures.py --pdf <论文.pdf> \
  --outdir /app/work/figures --index /app/work/figures_index.json
```

材料不是 PDF（如 txt/md/docx）时跳过 `extract_figures.py`，在 `uncertainty`
记录"无 PDF 图源，图页改用材料内已有图片或文字框"。

读回三个 JSON：

- `materials_index.json`：各文件 sha256、逐页文本、图表题注与页码；
- `manifest.json`：主题色/字体、每个版式的占位符（idx/类型/几何/默认字号）、
  `suggested_role_mapping`、`anomalies`、`existing_slides`、`content_box_in`；
- `figures_index.json`：候选图（页码、bbox、题注、置信度、sha256）。

**看图核对**：用 `read_image` 打开至少前 6 张候选图，确认裁到了图而不是正文；
裁错的删掉或重新裁剪。低置信度裁图必须在 `uncertainty` 标注。

## 3. 定主线与页计划（Agent 亲自）

按 `references/content-playbook.md`：

1. 写 `/app/work/fact_sheet.md`：研究问题、缺口、方法、结果（数值+单位+基线）、
   限制、图表清单；每条标 `fact / inference / gap` 并给定位。
2. 按场景（组会/答辩/评审/会议）定骨架与页数；60–75 秒/页，服从案例的
   `slide_count` 上限。
3. 逐页决定：角色（title/section/content/two_content/picture/closing/backup）、
   一句主张（标题）、≤5 条要点、1 张主图、证据定位、讲稿要点。
4. 对照 manifest 的 `anomalies`：无标题版式只用于 backup；正文框 <0.8in 的版式
   少写内容；无图片版式时图片走自由区域。

## 4. 写 outline.json（Agent 亲自，Step 5 的唯一输入）

按 `references/output-schema.md` §2 写 `/app/work/outline.json`。硬要求：

- 每页 `title` 是**可讲出口的主张**，不是"实验结果"这类名词标签；
- `layout` 从 manifest 抄写（版式名或索引），不凭记忆造；
- 每页 `evidence` 至少 1 条：`locator`（文件+页/节/图）+ `quote`（逐字，≤40 词）
  + `strength`（direct/indirect/inferred/gap）；
- 页上每个数字都要能在 evidence 的 quote 或 locator 指向的源页找到；
- `notes` 是完整讲稿（过渡句、数字读法、指图动作），不是要点复制；
- 超页数预算的内容降为 `type: backup`，并写入 `cut_log`，不得静默删除。

## 5A. 新建模式：模板内装配

```bash
python /skills/weekly-skill/scripts/build_deck.py --outline /app/work/outline.json \
  --template <模板.pptx> --out /app/output/deck.pptx \
  --max-slides <案例页数上限> --report /app/work/build_report.json \
  --footer "<页脚文字，如 研究组 · 2026>"
```

读回 `build_report.json`：

- `layout_usage`：每页实际版式与选择方式（模板继承对账依据）；
- 每页 `fit`：`est_h_pt / avail_h_pt / ratio`、`size_overrides_pt`、`needs_split`、
  `trimmed_count`；`trims` 是被裁掉的要点；
- `adaptations`：无标题/无正文版式时的文本框补偿；`warnings` 是待处理项。

`needs_split=true` 的页由你拆成两页（按论证单元拆），改 outline 重跑；迭代 ≤2 轮，
变更写入 `change_records`。

## 5B. 改编模式：保留原页，只改要求改的

```bash
python /skills/weekly-skill/scripts/edit_deck.py --deck <起始 deck.pptx> \
  --plan /app/work/edits.json --out /app/output/deck.pptx \
  --report /app/work/edit_report.json
```

`edits.json` 的操作见 `edit_deck.py` 文件头（replace_slide / insert_after /
insert_before / delete_slide / set_layout / update_text / replace_picture / move）。
需要重排的单页用 `replace_slide` + 新 page 规格（走同一条装配与容量阶梯），
不要整册重建；只改文字/图片/版式的页用对应的最小操作。
读回 `edit_report.json` 的 `preservation`：未要求改动的页必须 `preserved`；
`changed_unexpectedly` 非空时回查，不得带病交付。

## 6. 渲染 + 整册扫描（脚本 → 你决策）

```bash
python /skills/weekly-skill/scripts/render_preview.py --pptx /app/output/deck.pptx \
  --outdir /app/output/previews --report /app/work/render_report.json
python /skills/weekly-skill/scripts/check_deck.py /app/output/deck.pptx \
  --out /app/work/check_report.json --template <模板.pptx> \
  --pdf /app/output/previews/deck.pdf --previews /app/output/previews
```

1. 打开 `previews/contact_sheet.png` 与至少 4 张单页 PNG，逐页看：标题是否可读、
   有无溢出/遮挡、图是否变形、页脚页码是否一致、有无空白页。
2. `check_deck.py` 的 error 级必须处理：
   - `OVERFLOW_EST` → 删要点/降层级/拆页/换版式，回 Step 5 重跑；
   - `FONT_SIZE_FLOOR` → 抬回地板并裁剪，不得继续缩小；
   - `IMAGE_DISTORTION` → 按原生纵横比重放；
   - `PDF_PAGE_MISMATCH` → 重新导出；
   - `CONTRAST_LOW` → `build_deck.py --fix-contrast` 用主题色修复。
3. 修复循环 ≤2 轮；仍有 error 时 `status: partial` 并列出残留项。

## 7. 证据核验与契约输出

```bash
python /skills/weekly-skill/scripts/verify_evidence.py --outline /app/work/outline.json \
  --fulltext /app/work/materials_fulltext.txt --out /app/work/evidence_report.json \
  --figures-index /app/work/figures_index.json
```

`quote_mismatch` → 改成逐字引文；`unbacked_number` → 删数字或补证据；
`unknown_figure_ref` → 修图号。通过后把 `/app/output/result.json` 补成终稿：

`presentation`（deck/pdf 路径+页数+`layout_usage`）、`page_evidence_map`、
`speaker_notes`、`render_preview`、`sources`（含 sha256）、`cut_log`、`qa_prep`、
`uncertainty`、`change_records`，以及 `template_inheritance` / `consistency_scan` /
`evidence_verification` 摘要；`status` 按实际情况（complete/partial + 残留项）。

另写人类可读的 `/app/output/outline.md`：大纲 + 版式映射表 + 取舍表 + 问答清单。

```bash
python /skills/weekly-skill/scripts/check_result.py --result /app/output/result.json \
  --case /input/case.json
```

退出码 0 才算契约通过。也可用一条命令跑完三项验收：

```bash
python /skills/weekly-skill/scripts/final_check.py --deck /app/output/deck.pptx \
  --template <模板.pptx> --pdf /app/output/previews/deck.pdf \
  --previews /app/output/previews --outline /app/work/outline.json \
  --fulltext /app/work/materials_fulltext.txt --result /app/output/result.json \
  --case /input/case.json --out /app/work/final_check.json
```

## 预算与保底（900 秒 / 64 次请求内必须交付）

- 前 10 分钟：完成 Step 1–2 与 6–8 页大纲，先产出可打开的 pptx 与 `result.json`；
- 再花不超过 2 轮修复 `check_deck.py` 的 error 与 `verify_evidence.py` 的失败项；
- 时间不足时优先保：封面、问题、方法、主结果、结论五类页 + 每页证据；
  砍掉的页进 `cut_log`，`status` 写 `partial` 并列出未完成项；
- 任何一步失败都先保存已有产物，再写 `uncertainty`，不要清空 `/app/output` 重来。

## 硬规则（违反即产物不合格）

1. 新页只用 `safe_add_slide(layout)`：真实克隆版式，不复制现有页，杜绝 partname 碰撞。
2. 零硬编码视觉：不写字体名、不写 RGB 颜色；唯一显式排版是字号阶梯，全部记录在报告。
3. 字号有地板（标题≥20 / 正文≥14 / 图注≥10pt）：装不下走裁剪→缩字号→拆页。
4. 图片不变形：占位符 center-crop，自由区域原生纵横比 fit；缺图写 `[图缺失]`。
5. 每页有证据：locator + 逐字 quote；未改写事实，缺口显式标注。
6. 整册一致：标题/正文/图注/页脚/页码位置与字号统一，PDF 与 pptx 页数一致。

## 异常处理

所有失败路径带机器可读原因码，处置见 `references/exceptions.md`
（TEMPLATE_MISSING / LAYOUT_NOT_FOUND / NO_BODY_PLACEHOLDER / NEEDS_SPLIT /
IMAGE_DISTORTION / PDF_FONT_SUBSTITUTION 等）：能补偿的补偿并记录，
不能的落进 `uncertainty` / `null_reasons`，绝不静默吞掉。

## 适用边界

适用：给定模板 + 论文/材料 + 受众/时长/页数约束的学术汇报适配；换模板重跑，
产出自动跟随主题。不适用：无模板的通用 PPT 生成、论文精读本身、科研绘图素材生产。
不代答材料里不存在的数据——缺口如实标注是特性，不是失败。

## 文件与依赖

- `scripts/ppt_common.py` — 共享库（主题/几何/字号/测量/版式映射）
- `scripts/inspect_template.py` — 模板能力清单（只读）
- `scripts/parse_materials.py` — 材料索引（PDF/DOCX/文本，含 sha256）
- `scripts/extract_figures.py` — PDF 裁图（PyMuPDF 优先，Poppler 兜底）
- `scripts/build_deck.py` — 模板内装配（outline→版式克隆 + 容量阶梯）
- `scripts/edit_deck.py` — 改编既有 deck（对象级变更 + 保留证明）
- `scripts/render_preview.py` — PDF/PNG/contact sheet
- `scripts/check_deck.py` — 整册一致性审计
- `scripts/verify_evidence.py` — 引文/数字/图号核验
- `scripts/check_result.py` — result.json 契约校验
- `scripts/final_check.py` — 一条命令跑完 deck/证据/契约三项验收
- `references/output-schema.md` — 数据模式
- `references/adaptation-rules.md` — 映射/阶梯/字体颜色/图表/批量规则
- `references/content-playbook.md` — 主线与页级写法
- `references/exceptions.md` — 异常码字典

依赖：python-pptx ≥1.0（1.0.2 实测）、Pillow、lxml；PDF 解析用 PyMuPDF 或
Poppler（pdftotext/pdftoppm）；渲染用环境 LibreOffice（缺失时如实记录 render_gap）。
缺失时安装：`python -m pip install python-pptx Pillow lxml pymupdf`（无网络则记录
`MISSING_DEPENDENCY` 并改用可用路径）。

## 最小示例

见 `examples/outline.example.json`（含 title/content/picture/closing 四种页型、
证据与讲稿）与 `examples/run_example.md`（命令与示意输出；示例输出已标明为示例，
不冒充正式案例结果）。
