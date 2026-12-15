# 内容计划 content_plan.md 说明

`content_plan.json` 是 Skill 的唯一创作输入：你写它，脚本据此建 deck。本文中的所有片段都是**格式示例**，不是测评案例答案。

## 目录
1. 顶层结构
2. 每页（slide）字段
3. 写作规则：页数、要点、证据、讲稿
4. 完整片段示例

## 1. 顶层结构

| 字段 | 必需 | 说明 |
|-|-|-|
| `case_id` | 是 | 照抄 `case.json` 的 `case_id`/`id`；没有则用输入目录名 |
| `slides` | 是 | 页的数组，顺序即放映顺序 |
| `deck.short_title` | 否 | 页脚短标题（显示在内容页左下角） |
| `page_numbers` | 否 | `true`/`false`，默认给非封面页加页码 |
| `keep_original_slides` | 否 | 需原样保留的模板页序号数组（保留页排在最前） |
| `uncertainty` | 否 | 不确定事项数组，原样进入 `result.json` |
| `limitations` | 否 | 未能完成或质量受限之处 |

## 2. 每页字段

| 字段 | 必需 | 说明 |
|-|-|-|
| `id` | 建议 | 如 `s03` |
| `role` | 是 | `cover` `agenda` `section` `content` `figure` `two` `table` `ending` |
| `title` | 是 | 本页的一句话主张（标题） |
| `subtitle` | 否 | 副标题；封面以外慎用（会占用正文上方空间） |
| `bullets` | 否 | 要点数组，≤ 6 条 |
| `body_para` | 否 | 一段连贯文字（与 `bullets` 二选一） |
| `columns` | 否 | 2～3 栏对照：`[{"heading": "...", "bullets": ["..."]}]` |
| `figure` | 否 | `{"path": "...", "fig_id": "Fig. 3", "caption": "...", "source": "p.5, Fig. 3", "fit": "contain"}`；`fit` 可选 `contain`（默认，等比完整显示）或 `fill`（铺满并对称裁切） |
| `figures` | 否 | 图对象数组（同 `figure` 的字段），2～3 张并排；写了 `figures` 时忽略 `figure` |
| `table` | 否 | `{"header": ["...", "..."], "rows": [["..."], ...]}` |
| `takeaway` | 否 | 页底一句话结论条 |
| `notes` | 建议 | 讲稿（每页 60～150 字） |
| `evidence` | 内容页必需 | `[{"claim": "本页哪条内容", "source": "p.4, Section 3.2 / Table 2", "quote": "原文原句（数字必须带）", "confidence": "grounded"}]` |
| `layout` | 否 | 指定版式：名称（可部分匹配）或序号，来自 `inspection.json` |
| `clone_from` | 否 | 克隆模板已有页：序号，或 `"layout:Title Slide"`；保留该页的全部设计与格式 |
| `presenter` `affiliation` `date` | 封面 | 作者、单位、日期 |
| `replace` | 否 | 按形状名替换模板页上的固定文字：`{"形状名": "新文字"}` |
| `extra` | 否 | 按占位符序号填入：`{"2": "文字"}` |

组合规则：`figure` + `bullets` → 左文右图；`figure` 单独 → 大图 + 图注 + 来源；`figures` → 多图并排（有要点时图占上方 56%，要点在下方）；`table`、`columns` 各占满正文区。同一页只写其中一组，内容多就拆页。

不想手写 JSON 时，可以改写行式大纲再转换，格式见 [outline-format.md](outline-format.md)。

## 3. 写作规则

**页数与结构**：以 `task.md`/`case.json` 的页数、听众、时长为准。未规定时：封面 → 目录 → 研究问题/背景 → 方法 → 结果 2～3 页 → 限制/讨论 → 结论。结果页优先用原文图表。

**主张**：标题是结论而不是名词（「X 在 Y 条件下使 Z 提升 12%」优于「实验结果」）。每页只讲一个主张。

**要点**：中文每条 ≤ 40 字，英文每条 ≤ 90 字符；不粘贴原文长段，改写时保持数字、单位、比较方向不变。

**证据**：每张内容页至少一条 `evidence`。`source` 写到页码 + 章节/图表号；关键数字在 `quote` 里保留原句。原文只能支持较弱说法时，把主张改弱或标 `confidence: "inferred"`。

**图号**：沿用原文编号（`Fig. 3`、`图 3`、`Table 2`），不要重新编号；正文中提到而未展示的图表要删去引用或补上该页。

**讲稿**：`notes` 写「怎么讲」而非重复要点：先给结论，再指图说明，最后给过渡句。

## 4. 片段示例（仅示意格式）

```json
{
  "case_id": "example-only",
  "deck": {"short_title": "示例短标题"},
  "slides": [
    {"id": "s01", "role": "cover", "clone_from": 0,
     "title": "示例：一句主张式标题", "subtitle": "副标题（可选）",
     "presenter": "作者", "affiliation": "单位", "date": "2026-12",
     "notes": "开场：一句话说明要解决的问题。"},
    {"id": "s04", "role": "figure", "layout": "Title and Content",
     "title": "示例：带数字的结果主张",
     "figure": {"path": "work/figures/fig_p005_1.png", "fig_id": "Fig. 2",
                "caption": "示例图注（照抄或紧贴原文）", "source": "p.5, Fig. 2"},
     "bullets": ["要点一（不超过 40 字）", "要点二"],
     "takeaway": "本页结论",
     "evidence": [{"claim": "要点一", "source": "p.5, Fig. 2", "quote": "原文原句 71.2% to 79.3%", "confidence": "grounded"}],
     "notes": "先说结论，再指图解释两条曲线的差别。"}
  ],
  "uncertainty": ["示例：原文未给出方差，图中未标注误差范围"]
}
```
