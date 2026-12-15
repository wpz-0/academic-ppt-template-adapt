# 大纲格式 outline.txt 说明

大纲是 `content_plan.json` 的简化写法：不用写括号和引号，篇幅约为 JSON 的一半，引文里出现引号也不会出错。`scripts/make_plan.py` 把它转换成构建脚本读取的 JSON，并用同一套规则校验，有问题时按行号报错、不写出文件。

    python scripts/make_plan.py outline.txt --out content_plan.json

本文所有片段都是格式示例，不是测评案例答案。

## 行的类型

| 行 | 含义 |
|-|-|
| 空行、以 `//` 开头的行 | 忽略，可作注释 |
| `# 封面标题` 或 `# cover | 封面标题` | 新建封面页 |
| `## 角色 | 页面主张` | 新建一页；角色见下表 |
| `键: 值` | 设置一个字段 |
| `- 要点` | 加一条要点，可重复 |

以 `[` 或 `{` 开头的值按 JSON 读取（表格、分栏等）；`true`/`false` 按布尔值读取。

## 首个页面之前的字段（整册设置）

| 字段 | 说明 |
|-|-|
| `case_id` | 照抄 `case.json` 的 `case_id`/`id`，没有则用输入目录名 |
| `short_title` | 页脚短标题（可省） |
| `page_numbers` | `true`/`false`，默认给非封面页加页码 |
| `keep_original_slides` | 需原样保留的模板页序号，逗号分隔（可省） |
| `uncertainty`、`limitations` | 不确定事项、未完成事项，可重复，也可写在任何页面之后 |

## 页面字段

| 字段 | 说明 |
|-|-|
| 角色 | `cover` `agenda` `section` `content` `figure` `two` `table` `ending`；省略时为 `content` |
| `subtitle` | 副标题；封面以外慎用 |
| `presenter` | `姓名 | 单位 | 日期`，用于封面 |
| `layout` | 指定版式名称或序号，来自 `inspection.json`（可省） |
| `clone_from` | 克隆模板已有页的序号，保留该页的全部设计（可省） |
| `- 要点` | 每页不超过 6 条 |
| `body_para` | 一段连贯文字，代替要点 |
| `figure` | `图片路径 | 图号 | 图注 | 来源 | contain`，后四项可省；写两条以上即并排（最多 3 张） |
| `table` | `{"header": ["列1", "列2"], "rows": [["a", "b"]]}` |
| `columns` | `[{"heading": "栏标题", "bullets": ["要点"]}]`，2～3 栏 |
| `takeaway` | 页底一句话结论条 |
| `notes` | 讲稿，可重复，多行会合并成一段 |
| `ev` | 证据定位：`主张 | 来源 | 原文原句 | 置信度`，后两项可省；可重复 |

## 片段示例（仅示意格式）

```text
case_id: example-only
short_title: 示例短标题

# 示例：一句主张式封面标题
subtitle: 副标题（可选）
presenter: 作者 | 单位 | 2026-12
notes: 开场：一句话说明要解决的问题。

## figure | 示例：带数字的结果主张
clone_from: 1
- 要点一（不超过 40 字）
- 要点二
figure: work/figures/fig_p005_1.png | Fig. 2 | 示例图注 | p.5, Fig. 2
takeaway: 本页结论
ev: 要点一 | p.5, Fig. 2 | 原文原句 71.2% to 79.3%
notes: 先说结论，再指图解释两条曲线的差别。

## figure | 示例：两张图并排对比
figure: work/figures/fig_p003_1.png | Fig. 1 | 左图说明 | p.3, Fig. 1
figure: work/figures/fig_p006_1.png | Fig. 3 | 右图说明 | p.6, Fig. 3
ev: 两图对比 | p.3, Fig. 1; p.6, Fig. 3
```
