# 内容计划接口

以下片段仅示意字段。完整可执行示例见 [示例](../examples/example.md)。UTF-8 JSON，路径用绝对路径，来源键用 catalog.json 中相对输入根的原键。脚本不改输入。内容、语言及来源换成实际案例。

```json
{
  "case_id":"example-only",
  "constraints":{"audience":"实验室成员","slides":1,"seconds":30},
  "story":["对比相同负载下三个设置的单次延迟","单次测量不能确定稳定性"],
  "starting_deck":"start.pptx",
  "omitted_slides":{"1":"示例片段省略范围页","3":"示例片段省略讨论页"},
  "deck":{"short_title":"延迟测量示例"},
  "page_numbers":true,
  "slides":[{
    "id":"s01","role":"result","layout":1,"seconds":30,
    "from_slides":[2],"change":"恢复图号和单位，按模板的左右栏分配解释和原图。",
    "title":"同一负载下，设置 C 的单次延迟最低",
    "bullets":["A、B、C 分别用时 41、38、35 ms","每种设置只测量了一次"],
    "figure":{"path":"demo/panel.png","fig_id":"Fig. 1","caption":"各设置的延迟（ms）","source":"示例 p.3","fit":"contain","alt":"A 41、B 38、C 35 毫秒"},
    "notes":"先看三根柱子的高度，柱顶标出用时。C 在这次比较中用时最短。要判断排名能否保持，还需要重复测量。",
    "evidence":[
      {"claim":"三个设置的延迟及排序","file":"source.pdf","page":3,"source":"示例 p.3 Fig. 1","quote":"Fig. 1. Latency (ms): A 41, B 38, C 35.","confidence":"grounded"},
      {"claim":"每种设置仅一次","file":"source.pdf","page":2,"source":"示例 p.2 Method","quote":"One run per setting on the same simulated workload."}
    ]
  }],
  "uncertainty":["示例未报告重复试验的方差"],
  "limitations":[],
  "contract":{"slide_map":"$evidence_map","verification":"$checks"}
}
```

## 顶层与定位

- `case_id` 照录。`constraints.slides` 与 `seconds` 是目标整数，时间单位秒，合计所有页的 `seconds`。时间是上限时按计划值校验，并另记上限。`story` 写问题、策略、结果、限定条件和结论。`review` 存逐页复核意见。`uncertainty` 记录证据强度与未知项。`limitations` 填未完成事项，有内容会降为 partial。`contract` 的键是任务需要的附加顶层字段，值可给具体对象，或用 `$slides`、`$speaker_notes`、`$change_log`、`$pdf`、`$outputs` 等引用结果。别名不做类型推断。
- `slides` 依次列全稿。每页有 title、role、notes、evidence。页角色可选 cover / question / agenda / section / method / content / figure / chart / two / table / result / discussion / limitations / conclusion / ending。短报告合并方法和结果时可写 `"also_covers":["method"]` 标明该页兼顾的角色。角色不决定研究主张，优先自选 layout。不要把结论塞进只有标题的结束页。
- `file` 是来源键，`page` 从 **1** 起算，PDF 为物理页，PPTX 为页号，XLSX 为工作表序号并在 source 写 sheet 和单元格，文本与 DOCX 为 1 并写段号或行号。`source` 给听众可读的文献简称、页码、章节、图表或子图号。`quote` 选连续短引，少量换行可合并；表格跨行分为多条。`claim` 明确对应正文或备注中的哪项结论。有图无可提取文字时才用 `"visual":true`，另写具体图例、位置、读图方法与误差。推断用 `"confidence":"inferred"` 并明示边界。推导数字用 `number_review` 写出原始值、单位、公式、舍入和依据，保留原始短引，不能用此字段掩盖抄错。
- 有原稿时每个新页填 `from_slides`（1 起算，可多对多）和 `change`。必须逐页有去向，删去的旧页用 `omitted_slides` 逐项给出依据。新增页填 [] 并说明理由。目标模板的 `layout` 用 inspection 中全局序号（**0 起算**，优先）或唯一名称。`clone_from` 是目标模板已有页的 **0 起算** 序号，优先于 layout。适合依赖页级装饰的模板。`remove_shapes` 按名称删除旧图或样例形状，`replace` 按形状名替换固定文字，`extra` 按占位符 idx 字符串填值。检查是否有旧稿残留，克隆不会自动清空所有形状。非必要不用克隆。

## 页面组合

- 常规页选 `bullets` 字符串数组（最多六条，宜 2–4 条）或 `body_para`。`subtitle` 可选，封面可加 presenter / affiliation / date。`takeaway` 是底部结论，和正文共同使用，不要重复标题。页码和短页脚仅在模板需要时开启。
- 每页最多选一种展品。单个 `figure` 或 `chart` 可配 bullets。`text_fraction` 调整单图旁的文字宽度占比，默认 0.37。`figures` 为 1–3 个同构 figure 并排。`fit` 默认 contain，fill 会对称裁切，科学图应完整保留。源图标签与对应 evidence.source 中的 fig_id 一致。必要时 `body_box:[0.7,1.5,11.8,5.1]` 覆盖正文位置，单位英寸，依次是左上角 x、y 和宽、高，须量过模板再填。
- 原生表格示意 `"table":{"fig_id":"Table 1","caption":"延迟","source":"示例 p.4","header":["设置","延迟 (ms)"],"rows":[["A",41],["C",35]]}`。所有行列数相同。原生图表示意 `"chart":{"kind":"column","categories":["A","B","C"],"series":{"延迟":[41,38,35]},"unit":"ms","fig_id":"Fig. 1","caption":"各设置的单次延迟","source":"示例 p.3"}`。kind 可用 column、bar、line，值用 JSON 数字，百分比小数搭配 format 如 0.0%。有误差棒、多轴或非等间距 x 轴且无法准确重建时保留原图并说明。`columns` 只做 2–3 栏文字比较，如 `[{"heading":"方法","bullets":["…"]},{"heading":"局限","bullets":["…"]}]`。多图、表格、columns 不另配 bullets。

## 减少抄录

可用 `python -B scripts/locate.py work/catalog.json source.pdf 1 5` 按物理页显示带行号的原文。evidence 的 lines 为同一页内从 1 起算的闭区间，取代 quote。两者都有时必须一致。仅对已核实的连续行使用，跨页拆开。使用 `python -B scripts/locate.py work/catalog.json --plan plan.json` 可预查展开内容。运行后 content_plan.json 保留原句，audit.json 的 normalized_span 是统一字符、去空白后的零起算左闭右开偏移，重复时仅指第一次出现。图表编号需与 source 一致，包括子图后缀。工作簿核对适用于脚本新建的单一分类图，模板中额外图表需人工区分。
