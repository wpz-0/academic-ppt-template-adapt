# SUBMISSION — 学术 PPT 模板与格式适配 Skill

## 好任务：这道题解决什么真实问题

科研人员把一篇论文或一份研究材料整理成组会/答辩/评审汇报时，通常要同时处理四件事：
把内容压缩成一条可讲的主线、把内容放进课题组或单位的固定模板、保证图表与数字经得起追问、
以及导出后字体和版式不跑样。现有 Agent 的常见失败并不是"不会写 PPT"，而是：

- 把论文整段粘进默认模板，母版/版式/占位符并没有真正继承；
- 文本框溢出后靠把字号压到 8–10pt 硬塞；
- 图片被拉伸变形，图号与正文引用错位；
- 只修好封面和前三页，其余页面仍是旧模板；
- 交付只有 pptx，没有导出件、没有逐页来源，无法复核。

这道题要求把"模板套用、版式约束、字体颜色、图表适配、批量一致性、导出渲染"做成
可被 Agent 调用、可被他人复跑的流程。它值得做，因为学术汇报是科研协作的高频动作，
而"看起来像一份 PPT"与"能进入真实科研流程"之间，差的正是可编辑性、证据映射和导出一致性。

## 好作品：Skill 怎么用

### 入口与流程

入口是 `SKILL.md`。Agent 读取 `/input/case.json` 与 `task.md` 后，按七步执行：

1. 读输入、判断"新建"还是"改编既有 deck"，先写保底 `result.json`；
2. `parse_materials.py` 索引材料（逐页文本、题注、sha256）；
   `inspect_template.py` 生成模板能力清单（母版/版式/占位符/主题字体与颜色/字号阶梯/异常）；
   `extract_figures.py` 从 PDF 裁出候选图并记录页码与 bbox；
3. Agent 按 `references/content-playbook.md` 写事实底稿、定主线与页计划；
4. Agent 写 `outline.json`：每页一句主张、≤5 条要点、1 张主图、
   `evidence`（locator + 逐字 quote + strength）、讲稿与问答；
5. `build_deck.py` 在模板内装配：真实版式克隆、容量阶梯（裁剪→缩字号但不低于地板→拆页）、
   图片保纵横比、统一页脚/页码、备注写入 notes；
   若案例给了起始 deck，则改用 `edit_deck.py`，只改要求改的页并给出未改动页的保留证明；
6. `render_preview.py` 导出 PDF/PNG/contact sheet，`check_deck.py` 做整册审计；
7. `verify_evidence.py` 核验引文、数字与图号，`check_result.py` 校验 `result.json` 契约。

### 输入输出

- 输入：`case.json`（case_id、材料路径、模板路径、受众/时长/页数、output_contract）、
  论文/材料 PDF 或文本、模板 pptx、可选的起始 deck。
- 输出：`/app/output/deck.pptx`、`previews/deck.pdf`、逐页 PNG、`contact_sheet.png`、
  `result.json`（契约字段 + 页级证据映射 + 渲染记录 + 不确定性 + 变更记录）、
  `outline.md`（人类可读的大纲与版式映射表）。
- 适用：给定模板 + 材料 + 受众/时长/页数约束的学术汇报；换模板重跑，产出自动跟随主题。
- 不适用：无模板的通用 PPT 生成、论文精读本身、科研绘图素材生产。

### 关键设计

- **模板能力清单**：`inspect_template.py` 把"这个模板到底能做什么"变成机器可读的
  manifest（每个版式的占位符、几何、默认字号、角色匹配分、异常），后续版式选择与
  继承审计都以它为依据，而不是凭记忆猜版式名。
- **容量阶梯**：先用真实字体度量估算文本高度（CJK 感知），装不下时按
  "裁剪深层要点 → 等比缩字号但不低于 14pt → 标记 needs_split 由 Agent 拆页"处理，
  绝不把字号压到不可读。
- **零硬编码视觉**：装配脚本不写字体名、不写 RGB 颜色，只写字号并全部记录；
  对比度不足时用主题色（lt1/dk1）修复并记录。
- **改编模式**：`edit_deck.py` 支持 replace_slide / insert / delete / set_layout /
  update_text / replace_picture / move，逐操作记录前后文本哈希；
  `preservation` 证明未要求改动的页没有被意外修改。
- **证据闭环**：每页 evidence 必须给 locator + 逐字 quote；`verify_evidence.py`
  检查引文是否逐字出现、页上数字是否有出处、图号是否存在。

## 好效果：对照与证据

### 本地合成对照（非平台正式评测）

在 `local_tests/ppt710/` 的合成论文与默认模板上，用同一份检查器对比两份 5 页 deck：

| 指标 | 朴素基线（整段粘贴、9pt、硬编码字体/颜色、拉伸图片、无备注） | 本 Skill 产物 |
|-|-|-|
| error 级问题 | 6 | 0 |
| warning 级问题 | 20 | 0 |
| 硬编码字体覆盖 | 10 处 | 0 |
| 硬编码颜色覆盖 | 5 处 | 0 |
| 缺备注页 | 5 | 0 |
| 使用的版式 | 仅 Blank | Title Slide / Title and Content / Picture with Caption / Two Content |

对照数据见 `examples/local_ab_comparison.json`。该基线是刻意构造的反例，
不是平台的基础 Agent；平台会用自己的固定案例生成正式对照。这里只说明检查器能识别
题面点名的失败模式，且本 Skill 的装配路径能避开它们。

### 与评分维度的对应

- 实际效果（40）：`layout_usage` 证明版式真实继承；`page_evidence_map` 与
  `verify_evidence.py` 证明内容与源材料一致；页型覆盖封面到结论；
  `build_report.json` / `check_report.json` / `render_report.json` 支持他人复跑。
- 使用增益（25）：一次装配 + 至多两轮修复；容量阶梯减少人工返工；
  改编模式避免整册重排；所有修复都有机器可读记录，增益可验证。
- 创新增益（15）：模板能力清单 + 异常感知映射、CJK 文本度量与容量阶梯、
  零硬编码装配、证据机器核验、改编模式的保留证明，都是基础 Agent 难以稳定实现的能力。
- 可靠体验（10）：`SKILL.md` 给出触发条件、完整命令与异常码；脚本对缺模板、
  缺版式、缺图、缺渲染器都有显式降级路径；`check_result.py` 在提交前拦截契约缺口。
- 生态贡献（10）：`README.md`、`references/` 四份规则文档、`examples/` 最小示例、
  合成 A/B 对照与本地测试脚本（测试脚本不随包提交），可直接复用。

### 诚实声明

- 未运行平台的 3 个正式案例，也未生成任何平台分数；正式对照由平台执行。
- 本地没有 LibreOffice，PDF/PNG 渲染路径只做了"缺渲染器"的降级测试；
  有渲染器的环境会走 `soffice → pdftoppm → contact sheet` 的完整路径。
- 文本高度是估算，最终以 PDF 渲染为准；图裁剪是候选，必须目检。
- `status` 会按实际情况写 `complete` 或 `partial`，残留项列入 `uncertainty`。

## 文件清单

```
SKILL.md                     Agent 入口与七步流程
README.md                    使用说明、依赖、测试、限制
references/output-schema.md  outline.json / result.json / case 数据模式
references/adaptation-rules.md  映射、容量阶梯、字体颜色、图表、批量一致性
references/content-playbook.md  论文主线、页型配方、标题/要点/讲稿写法
references/exceptions.md     异常码与处置
scripts/ppt_common.py        共享库
scripts/inspect_template.py  模板能力清单
scripts/parse_materials.py   材料索引
scripts/extract_figures.py   PDF 裁图
scripts/build_deck.py        模板内装配
scripts/edit_deck.py         改编既有 deck
scripts/render_preview.py    PDF/PNG/contact sheet
scripts/check_deck.py        整册审计
scripts/verify_evidence.py   证据核验
scripts/check_result.py      契约校验
scripts/final_check.py       一条命令跑完三项验收
scripts/contact_sheet.py     拼图
requirements.txt             依赖与安装说明
examples/outline.example.json  最小 outline（示意）
examples/run_example.md      调用示例（示意输出已标注）
examples/local_ab_comparison.json  合成 A/B 对照（非正式评测）
```

## GitHub

本题作品的公开仓库链接见 `GITHUB_URL.txt`（提交前用未登录浏览器验证可打开）。
