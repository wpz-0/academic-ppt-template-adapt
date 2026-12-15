---
name: academic-slide-evidence
description: 从论文生成学术 PPT，组织页级主张、讲稿和来源，按指定母版编辑或迁移起始 PPTX，按受众、时长、页数生成可编辑学术汇报，核验原文、逐页讲稿、版式、图表、字体和真实 PDF/PNG 导出。用于组会、答辩、会议报告、整册换模版和修复幻灯片。
---

# 用指定模板交付有证据的汇报

先读实际任务和文件。以原任务的语言、受众、时间、页数、原稿保留项、必用图表、文件名及 output_contract 为准。以下脚本负责机械核验。你负责完整阅读、取舍、科学解释、检查预览、修复和最终合同。禁止从文件名、任务标签、起始稿或演示示例推断实验事实。

## 1　检查输入并锁定约束

在平台上用以下路径。其他环境只需改变量。每次独立调用 shell 需重设变量，路径含空格时始终加引号。工作目录与输出目录分开。

```bash
S=/skills/weekly-skill/scripts
I=/input
W=/app/work
O=/app/output
mkdir -p "$W" "$O"
cat "$I/case.json"
find "$I" -type f
# 阅读实际 task.md 以及材料说明，识别哪个是目标模板、哪个是原稿
python -B "$S/sources.py" "$I" "$W"
# 将 T 设为刚确认的目标模板绝对路径
python -B "$S/inspect_case.py" --input-dir "$I" --template "$T" --out "$W"
```

看 `inspection.json` 的母版、所有版式与占位符编号和位置。模板带示例页时先看示例页和母版装饰。不要默认第一个文件是模板。多个模板按任务指定，只有原稿且允许沿用时才以原稿为模板。模板缺失须报告并保留可做的证据计划。依赖、恢复和复核见 [操作说明](references/rules.md)。

## 2　先建立科学主线和迁移表

- 打开 `catalog.json`。每个来源对应一份 `src*/all.txt`，分页顺序为物理页，从 1 开始。把所有论文、补充材料分段读到末尾，核对方法、结果、图注、局限和反例。正文扫描或公式乱码时渲染原页，必要时 OCR，再对照原图。记录未读范围和原因。不能只读摘要或仅用关键词片段。
- 为每个要求列出目标页、原稿页、原文定位、可接受解释和不确定性。对起始稿逐页逐对象读 `objects`、`notes` 和图表数据，检查原稿错引并据论文修正。保留规定内容、顺序、图片与讲者意图。不同模板用 `starting_deck` 和 `from_slides` 写明重排、合并、修订、删减理由。保持原稿样式的任务可以原稿作模板并 `clone_from`，显式移除残留；禁止以另做一套无关新稿代替改稿。
- 写 `$W/plan.json`，字段见 [计划接口](references/content-plan.md)。先分配总页数与各页秒数，再选布局。标题给出可证实的单一主张，正文让听众知道比较谁、为什么重要、在哪些条件下成立。每页包括封面、结论都有来源与可直接讲的备注。每条主张配原句或图中定位，记录样本、分母、单位、基线、时间窗和误差。区分显著性与效应大小、相关与因果、百分点与相对变化。结果页交代边界，结尾回答开场问题。口头过渡说出下一步要解决的问题。
- 图表优先用真实原图或精确数据。按原标号及子图字母，保留坐标单位、图例和误差。用 `python -B "$S/sources.py" "$PDF" "$W/panel.png" --page 4 --box 35 92 555 370` 精裁，数字仅示意，先不传 box 查看整页。也可运行 `extract_assets.py --input-dir "$I" --pdf "$PDF" --out "$W/candidates"` 寻找候选框，逐个目检后再用。没有确切数值绝不从像素猜测并绘制新数据。

### 页序和证据先行

用 [组织与校对](references/sequence.md) 先分配页码、讲解秒数与必须保留的材料。新版为每页设置唯一稳定 id。凡有原文明确列出组别和数值的原生图表，优先填写 bindings。运行 `python -B "$S/ledger.py" "$W/plan.json" > "$W/preflight.json"`，修复 errors，未绑定单元格逐个复核。首次生成记录全部新增，之后在相同输出目录复跑，核对 ledger.json 的 diff，确认非目标页没有意外改动。


## deck-r5 · objects

改稿时先复制上一版计划。用 python -B "$S/scoped.py" "$W/plan.json" "$W/edits.json" "$W/revised.json" 生成新计划，再将 revised.json 传给主管线。edits.json 是数组，每项如 {"id":"s03","field":"notes","before":"旧讲稿","after":"新讲稿"}，before 必须与原字段完整一致。冲突、重复、直接改变页身份或保护字段均停止。scoped.json 留存范围和前后摘要，校验计划在重建前没有额外变更。

在相同输出目录、相同 case_id 下保留 object-history.json，重跑后检查 objects.json。按稳定页 id 和形状编号对比实际对象边界、图片哈希、表格、图表、讲稿、版式。若存在 edit_guard，未授权页变化将导致 partial。首次只有新增记录；编号重排可误报，字体差异及主题变化仍需逐页看渲染。

运行 run_pipeline.py 自动执行上述检查，异常写入 failures。示例完成后用 python -B examples/extensions.py out work 验证正常和扰动输入。

## 3　尽早落盘、渲染、复查

```bash
python -B "$S/run_pipeline.py" --template "$T" --plan "$W/plan.json" --case "$I/case.json" --work "$W" --out "$O"
```

在预算前半段完成首版并保存。默认保留主题。脚本会先保存初步状态和首版 PPTX，独立运行目录避免误用旧导出。看到 PARTIAL/FAIL 时读 `result.json` 的 steps、checks 和 `audit.json`。不能依赖进程退出码。若重建失败，检查新 run 目录，勿误交旧稿。

1. 对照 `overview.png` 及每张 `png/slide-*.png` 和原图，特别检查小字、角标、截断、字体替代、顺序、页脚与标志叠压。无法看图要说明。按页记录观察和修正，尽量一次集中修复。先改写、再调整版式与图文占比；固定页数时把次要细节转入备注。不可改变科学结论以通过检查。修订计划再运行，确认最后的 PDF 和 PNG 来自同一份 PPTX。
2. 对照 `audit.json` 中每页 visible、notes、链路、证据和 review。逐个解释未匹配数字（含符号、推导式和单位），逐项解除或披露警报。引文命中只代表原句存在，逐条判断其是否真的支持标题和讲稿。将目检结果、剩余偏差和依据写入最终结果。无法确定、材料缺失、软件失败分开写。
3. 最后重新读取原 `output_contract`，对照 `result.json` **顶层**所有字段、嵌套结构、枚举、文件名和路径。脚本只映射常见别名。按要求填 `plan.contract` 或在最后一次运行后用 Python 写回精确结构。任务要求的其他文件实际生成并逐一打开，路径相对输出根。若合同禁止额外字段，保留详细记录为旁文件，主 JSON 只放合同字段与 case_id。不用空壳或自评替代交付；尚有实质缺口标 partial。不要把工作目录或示例当正式结果。
