---
name: academic-ppt-adapt
description: 把论文或研究材料套进指定的 PPT 模板，生成可继续编辑的 pptx、与之一致的 PDF/PNG 导出件、逐页证据映射和逐页版式变更记录。当用户要求按模板制作学术汇报/组会/论文答辩/项目汇报幻灯片，把论文或文档整理成 PPT，做模板适配（母版、版式、占位符、主题字体与主题色），或处理幻灯片里的文本溢出、标题过长、图表变形、图号与引用错位、中英文字体回退、整册一致性、导出渲染核对时使用；也适用于输入包含论文 PDF、模板 pptx、case.json/task.md 约束（页数、听众、时长）的任务。
---

# academic-ppt-adapt：学术 PPT 模板与格式适配

把「论文/材料 + 模板」变成「可编辑 pptx + PDF/PNG + 证据映射 + 检查记录」。
分工：**脚本负责版式与核验（确定性），你负责内容、事实与证据（判断）**。

## 必须遵守

- 先读真实文件，不根据文件名或领域标签猜测内容；`task.md` 与 `case.json` 的约束（页数、听众、时长、必含内容）优先于本文件的默认值。
- 模板是事实：不新建空白演示，不换主题色，不重画母版；每一页都必须绑定模板自带的版式。
- 页面上的每个数字、图号、结论都要能定位到原文（页码 + 章节/图表号）；原文没有的内容不写，推断内容标注 `confidence: "inferred"`。
- 每一步的产物都写入磁盘；中途失败也要留下 `result.json` 并如实写 `status`，不补造结果。
- 时间预算紧：计划一次写好，整套流程通常只需运行 2～3 次流水线。

## 工作流

设 `SKILL_DIR` 为本文件所在目录（评测平台为 `/skills/weekly-skill`），`WORK` 为工作目录（默认 `/app/work`），`OUT` 为输出目录（默认 `/app/output`）。目录不可写时改用当前目录下的 `work/`、`output/`，并在 `result.json` 里注明。下文 `$PY` 指 `python3`（或 `python`）。

**第 0 步 依赖**：`$PY -c "import pptx"`。报错则执行 `$PY -m pip install python-pptx`（超时 120 秒）。仍不可用时走「降级路径」。

**第 1 步 看清输入和模板**

```bash
$PY $SKILL_DIR/scripts/inspect_case.py --input-dir /input --out $WORK [--template 模板.pptx]
```

输出：工具链是否可用、输入文件清单、模板的母版/版式/占位符（类型、序号、位置尺寸）、主题字体与主题色、模板已有页面。据此决定每页用哪个版式、是否克隆模板示例页。

**第 2 步 提取可引用的素材**

```bash
$PY $SKILL_DIR/scripts/extract_assets.py --input-dir /input --out $WORK [--pdf 论文.pdf]
```

输出 `$WORK/source_text/page_NNN.txt`（按页文本，页码即定位依据）、`$WORK/figures/`（论文图表裁剪图）、`$WORK/figures_index.json`（图表号、页码、图注、文件路径）。阅读全文文本，确定研究问题、方法、结果、限制。

**第 3 步 写内容计划** `content_plan.json`（字段与写法见 [references/content-plan.md](references/content-plan.md)）。这是你唯一需要创作的文件：每页一句主张、要点、图表引用、讲稿、证据定位。

**第 4 步 构建、检查、导出（一条命令）**

```bash
$PY $SKILL_DIR/scripts/run_pipeline.py --template 模板.pptx --plan content_plan.json \
    --out $OUT --work $WORK --case /input/case.json --source-text $WORK/source_text
```

生成 `$OUT/deck.pptx`、`deck.pdf`、`png/slide-NNN.png`、`checks.json`、`build_report.json`、`changelog.json`（逐页版式变更记录）、`result.json`。脚本会：克隆模板页或按版式新建、把内容写入正确的占位符、按字号阶梯适配溢出、等比放置图表并写图注与来源、处理缺失字体、统一页码页脚、删除空占位符。

**第 5 步 看图核对**：逐张查看 `png/slide-NNN.png`，并读终端输出的 `FAIL` / `warn`。重点看：文字是否溢出或被遮挡、图表是否变形或过小、标题层级是否一致、封面到结论是否齐全。需要修改时**只改 `content_plan.json`**（精简要点、拆页、换版式名、改图），再跑第 4 步。最多循环 2 轮；仍有问题的页在计划的 `uncertainty` 中写明。

**第 6 步 收尾**：确认 `result.json` 的 `status`（`complete` / `partial` / `failed`）与实际情况一致，`case_id` 正确，`uncertainty`、`limitations` 写清未解决项。若 `case.json` 有 `output_contract`，其字段已按别名填入 `output_contract`，未能对应的字段列在 `unfilled_contract_fields`，请手动补上。

## 写内容时的硬规则

- 页数、听众、时长以 `task.md`/`case.json` 为准；没有规定时按每页约 1 分钟估算，默认 8～14 页。
- 结构覆盖：封面、目录或问题、方法、结果（含图表）、限制或讨论、结论；致谢/参考文献按需。
- 标题写成一句话主张；每页要点不超过 6 条，每条中文不超过 40 字或英文不超过 90 字符。超出部分脚本会移入讲稿并记录，但应尽量避免。
- 图表：使用 `figures_index.json` 中的裁剪图或材料自带图片，`fig_id` 与 `source` 照抄原文（如 `Fig. 3`、`p.5`）；正文提到的图表必须在某一页展示并带图注。
- 字号阶梯、版式与图表规则见 [references/rules.md](references/rules.md)；各种失败情况的处理见同文件的「异常处理」。

## 异常处理速查

| 现象 | 处理 |
|-|-|
| 找不到模板 pptx | 列出 `/input` 全部文件；若材料是 pptx 起始稿，它本身就是模板；仍没有则如实报告，不自行造模板 |
| 模板缺少所需版式 | 在计划里用 `layout` 指定现有版式名；脚本对缺失的标题/正文占位符自动用同主题文本框补位并记录 |
| 文本溢出 | 先精简要点或拆页；不要把字号压到 12pt 以下；仍溢出时在 `uncertainty` 记录 |
| 字体缺失 | 默认策略 `substitute-missing` 会替换为已安装的同类字体并写入变更记录；要求保留原字体时加 `--font-policy keep` |
| 图表文件缺失/不支持 | 记录原因，页面保留图注与来源并写明「图缺失」，状态标 `partial` |
| 导出失败 | 查看 `export_report.json` 的 `messages`；保留 pptx，`status` 标 `partial` 并说明未能渲染 |
| python-pptx 不可用（降级路径） | 仍完成第 1～3 步，输出 `content_plan.json`、`figures_index.json`、`result.json`（`status: "failed"`，写明依赖缺失），不伪造 pptx |

完整说明见 [references/rules.md](references/rules.md)。

## 文件与示例

- `scripts/inspect_case.py` 环境与模板结构；`extract_assets.py` 素材提取；`build_deck.py` 构建；`check_deck.py` 核验；`export_deck.py` 导出比对；`run_pipeline.py` 串起后四步并生成 `result.json`。
- 最小调用示例（输入、命令、示意输出，均为示例而非测评结果）：[examples/example.md](examples/example.md)，可用 `examples/make_demo_inputs.py` 在本机复现。

## 限制

- 文本溢出与字号适配基于字体度量估算，不是像素级测量；以导出的 PNG 为最终依据。
- 图表区域靠版面几何自动识别，复杂排版（多子图、跨栏图）可能需要手动指定裁剪范围或使用材料自带的图片文件。
- 本 Skill 不判断科学结论是否正确，只保证内容可定位到原文、版式可复核。
