# SUBMISSION — 学术 PPT 模板与格式适配（ppt-710fbc72）

作品：`academic-ppt-adapt`，一个可被 Agent 加载的 Skill。把论文/研究材料套进**指定的真实模板**，交付可编辑的 pptx、与之一致的 PDF/PNG、逐页证据映射和逐页版式变更记录。

## 好任务：这道题解决什么真实问题

科研人员换一套会议或单位模板时，问题不是“换个配色”。母版、版式、标题带和页内空间都变了：照搬旧稿会出现标题折成三行、正文被压到不可读、图表被拉伸、图号与正文对不上，而且往往只有前几页被认真改过，其余页仍是旧样式。导出 PDF 后还会出现字体被替换、图片丢失。

现有做法难以进入真实科研流程，原因是三件事没有被固定下来：**模板是否被真正继承**（母版/版式/占位符关系可查）、**页面内容是否能回到原文**（数字、图号、结论有定位）、**整册结果是否可复跑核对**（每一处版式调整都有记录，导出件与源文件一致）。本题把这三点变成可验证的交付要求，所以值得做。

## 好作品：Skill 怎么用

### 调用方式

```bash
python scripts/inspect_case.py --input-dir /input --out WORK [--template 模板.pptx]   # 1 环境、输入、模板结构
python scripts/extract_assets.py --input-dir /input --out WORK                        # 2 分页文本、图表裁剪、图表索引
# 3 Agent 阅读材料后先写行式大纲 outline.txt，再转换（也可以直接写 JSON）
python scripts/make_plan.py outline.txt --out content_plan.json
python scripts/run_pipeline.py --template 模板.pptx --plan content_plan.json \
       --out OUT --work WORK --case /input/case.json --source-text WORK/source_text     # 4-5 构建、检查、导出
```

Agent 先看整册缩略总览 `OUT/contact/contact-NN.png`（每张 6 页），再打开需要核对的单页图 `OUT/png/slide-NNN.png`，只修改计划并重跑（通常 2～3 次流水线即可），最后得到 `result.json`。

### 输入与输出

- 输入：论文 PDF（或 DOCX/PPTX/文本材料）、模板或起始稿 pptx、`case.json`/`task.md` 中的页数、听众、时长约束。
- 输出：`deck.pptx`（可编辑）、`deck.pdf`、`png/` 逐页渲染图、`contact/` 缩略总览、`content_plan.json`、`result.json`（状态、输入输出、逐页证据映射、不确定性、变更记录）、`checks.json`、`build_report.json`、`changelog.json`、`export_report.json`。

### 关键方法

1. **模板真实继承**：每页都通过模板版式创建，或深拷贝模板示例页（形状、关系、背景）并仍绑定同一版式；克隆页的文字按“保留原段落与字体格式”逐段替换。不改幻灯片尺寸、不重建主题色、不删母版装饰。模板缺标题/正文占位符时在版心内用主题字体文本框补位并记录。
2. **可解释的字号阶梯**：宽屏标题 ≤ 36pt、正文 ≤ 24pt（窄屏 28pt / 18pt），正文不大于标题 − 8pt，图注 12pt、来源 9pt、页码 11pt；起始值取“模板继承字号”与上限的较小者，放不下时按 0.9→0.8→0.7→0.62 倍下调并逐条记录所需高度与可用高度。标题超过两行时先拆成“标题 + 副标题”，而不是一味缩小；内容较少的页在内容区垂直居中。
3. **图表适配**：从 PDF 自动找出图表区域（嵌入位图 + 聚类矢量线条，并并入刻度与图例文字），关联最近的 `Figure/Fig./Table/图/表` 图注，生成带页码与坐标的图表索引；识别不准时用 `crop_figure.py` 按页码与位置手动裁剪并登记。嵌入时等比缩放居中，记录原始像素、显示尺寸、有效分辨率；支持单图、左文右图和 2～3 张图并排（各带图注与来源）；矢量图转 300 dpi 位图并记录；图注沿用原文图号并附 `Source: 页码/图表号`。
4. **字体与颜色**：新文字使用主题字体与主题色；主题字体在本机缺失时在主题字体方案层替换为已安装的同类字体（保留 `+mn-lt/+mn-ea` 继承关系），强调色对比度不足 4.5:1 时自动加深，全部写入变更记录。
5. **整册一致性与核验**：非封面页统一页码与页脚短标题，空占位符一律删除；检查脚本核对模板继承、形状越界、图片变形、文本溢出估算、正文数字能否在原文逐字找到、图号引用是否有对应图、pptx/PDF/PNG 页数与标题是否一致、PDF 内嵌字体是否被替换、环境是否有中文字体。导出后的逐页图自动拼成缩略总览，Agent 看一两张图就能发现版面问题。

### 适用条件与依赖

- Python 3.8+，`python-pptx`（必需，缺失时脚本给出安装命令）；PDF 文本与渲染依次尝试 `PyMuPDF`、poppler、Ghostscript、`pypdfium2`、`pypdf`（均可选，一个都没有时跳过 PDF 提取并记录）；LibreOffice（导出，Windows 上可回退到 PowerPoint COM）；`Pillow`（拼总览图，可选）；`fc-list` 等字体发现工具（可选，缺失时不做字体替换并记录“无法发现字体”）。
- 资源共 18 个 UTF-8 文本文件（含 `SKILL.md`、`SUBMISSION.md`、`GITHUB_URL.txt`），约 180KB，无二进制、无外部下载。

## 好效果：对比与证据

**说明**：平台的基础 Agent / Skill Agent 对照与打分由组织方在 3 个固定案例上生成，我没有这些对照结果，这里不提供、也不推测平台分数。以下是我在开发机上实际运行得到的证据，任何人可用 `examples/make_demo_inputs.py` 复现。

| 运行 | 输入 | 结果 |
|-|-|-|
| 示例流程（JSON 计划） | 自建模板（1 母版、11 版式、2 张示例页）+ 8 页英文计划 | `complete`：8 页 pptx、8 页 PDF、8 张 PNG、2 张总览图，页数一致；克隆页保留模板的标题带装饰线；SVG 图转位图有记录 |
| 大纲流程 | 同一模板 + 8 页行式大纲（经 `make_plan.py` 转换） | `complete`：8 页全部渲染；第 7 页两张图并排并各带图注与来源；短内容页在内容区垂直居中 |
| 中文内容 + 论文 PDF | 同一模板 + 从样例论文 PDF 提取的图表 + 7 页中文计划 | 7 页全部渲染正常；正文数字 `71.2%`、`79.3%`、`5`、`0` 均可在原文逐字找到 |
| 手动裁剪 | 样例论文 PDF 第 2 页，按比例框裁剪 | 裁剪成功并写入图表索引（页码、路径、图号、方式） |
| 异常注入 | 故意引用不存在的图片 | 状态降为 `partial`，`result.json` 列出“第 6 页图片文件缺失”，其余 6 页正常交付 |

单册耗时：8 页约 2 分钟（本机 PowerPoint 导出占绝大部分），模型只需写一份计划并运行 2～3 次流水线。

相对“把论文粘进默认模板”的常见做法，本作品稳定保证的是：每页都绑定模板版式、没有图片变形、没有残留空占位符、每处字号调整和字体替换都有记录、导出件与 pptx 逐页一致、页内数字可回溯到原文。这些是基础 Agent 难以每次都稳定做到、而本 Skill 通过脚本确定性完成的部分。

### 已知限制

- 文本溢出与字号适配基于字体度量估算，不是像素级测量，最终以导出的 PNG 为准。
- 导出路径只在 Windows + PowerPoint 环境下实跑验证；LibreOffice 导出、poppler / Ghostscript / `pypdfium2` 渲染回退和 `pypdf` 文本回退按相同接口实现，但未在本地实跑。
- 缩略总览依赖 `Pillow`（或 `PyMuPDF`），都缺失时跳过并记录，不影响其余产物。
- 图表区域靠版面几何识别，多子图或跨栏图可能需要手动指定裁剪范围或使用材料自带图片。
- 本 Skill 不判断科学结论是否正确，只保证内容可定位到原文、版式可复核。

## 文件清单

```text
SKILL.md                       Skill 入口：用途、工作流、硬规则、异常速查
scripts/common.py              文本度量、字号阶梯、字体回退、颜色对比度、PDF 工具
scripts/inspect_case.py        环境、输入文件与模板结构（母版/版式/占位符/主题）
scripts/extract_assets.py      论文分页文本、图表区域裁剪、图表索引
scripts/crop_figure.py         按页码与位置手动裁剪图表，可写入图表索引
scripts/make_plan.py           行式大纲转内容计划（按行号报错）
scripts/build_deck.py          按计划构建 pptx（克隆/版式、占位符填充、单图/多图、表格、页码）
scripts/check_deck.py          模板继承、越界、变形、溢出、数字溯源、图号引用等核验
scripts/export_deck.py         pptx → PDF → PNG（多引擎回退），并比对页数、标题与字体
scripts/contact_sheet.py       逐页图拼成缩略总览
scripts/run_pipeline.py        串起构建、检查、导出并生成 result.json
references/content-plan.md     内容计划的字段说明与写作规则
references/outline-format.md   行式大纲的语法说明
references/rules.md            字号阶梯、模板继承、图表、字体规则，核验清单与异常处理
examples/make_demo_inputs.py   生成示例模板、示例图与示例计划
examples/example.md            最小调用示例（输入、命令、示意输出，均标注为示例）
GITHUB_URL.txt                 本作品的 GitHub 公开仓库地址
```
