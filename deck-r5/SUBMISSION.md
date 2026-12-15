# 学术汇报的页序、证据与修订 · deck-r5

公开版本见 [academic-slide-evidence](https://github.com/wpz-0/academic-ppt-template-adapt/tree/main/deck-r5)。本目录是可独立安装的 Skill。使用入口为 [SKILL.md](SKILL.md)。

## 好任务

研究者把组会报告改成限时会议报告时，需要同时保住结论的适用条件、原图的单位、比较基线和会务指定的母版。例如，摘要和讨论可能都写了同一百分比，全文里搜得到这个数，仍无法证明它属于本页所指的那组样本。再如，母版各有名为“正文”的版式，单看名称无法确定哪一个真正生效。最后导出时如果字体回退导致图注换行，源稿里的几何检查也发现不了全部问题。

本作品把核查单位缩小到单页。要能从放映页回到具体原文、原稿对象、模板链和最终渲染，定位错误后只改计划并复跑。最适合已有正式模板、论文和需要迁移的原稿的组会、会议和答辩。

## 好作品

## deck-r5 · objects

改稿时先复制上一版计划。用 python -B "$S/scoped.py" "$W/plan.json" "$W/edits.json" "$W/revised.json" 生成新计划，再将 revised.json 传给主管线。edits.json 是数组，每项如 {"id":"s03","field":"notes","before":"旧讲稿","after":"新讲稿"}，before 必须与原字段完整一致。冲突、重复、直接改变页身份或保护字段均停止。scoped.json 留存范围和前后摘要，校验计划在重建前没有额外变更。

在相同输出目录、相同 case_id 下保留 object-history.json，重跑后检查 objects.json。按稳定页 id 和形状编号对比实际对象边界、图片哈希、表格、图表、讲稿、版式。若存在 edit_guard，未授权页变化将导致 partial。首次只有新增记录；编号重排可误报，字体差异及主题变化仍需逐页看渲染。

运行 run_pipeline.py 自动执行上述检查，异常写入 failures。示例完成后用 python -B examples/extensions.py out work 验证正常和扰动输入。


将本目录作为一个技能安装。让 Agent 按实际任务读取 case.json、任务书和全部材料。详见 [字段](references/content-plan.md)、[运行和异常处理](references/rules.md)、[可执行示例](examples/example.md)。以下在技能根目录运行，T 为实际目标模板，W 为工作目录，O 为专用交付目录，I 为输入根。

```bash
python -B scripts/sources.py "$I" "$W"
python -B scripts/inspect_case.py --input-dir "$I" --template "$T" --out "$W"
# Agent 通读来源后写入计划，保留每项主张的定位、原稿去向、受众和讲解时长
python -B scripts/run_pipeline.py --template "$T" --case "$I/case.json" --plan "$W/plan.json" --work "$W" --out "$O"
```

1. 按文件和物理页分别提取原文，记录哈希、原稿图表和备注。由 Agent 编排问题、方法、结果与限制，注明哪些是直接证据、计算或推断。原稿到新页用多对多映射，删除须写理由。
2. 从真实模板的版式或样例页起步。标题和正文优先沿用占位符，溢出按字号与版心处理，保留模板主题。精确数据可生成带工作簿的原生图表和可编辑表格；复杂图像按比例嵌入，支持原图和裁图的哈希追踪。
3. 保存后重新打开源稿，沿关系链核对版式、母版与主题 XML 摘要。检查实际备注、表格每格、图表系列、图号及引文。以相同演示文件真实导出 PDF，再逐页生成 PNG。对照每页文字、图像区域、字体与可估计的对比度，最后看整册和原尺寸预览。
4. 交付 deck.pptx、deck.pdf、png/、overview.png、review.md 和结构化 result.json。audit.json 逐页列出证据、偏差和迁移，其他构建日志保留环境与修订。按各任务原合同检查字段、名称、类型和文件。缺件、判断不确定、工具失败分别记录。

本版复用作者 academic-slide-evidence 的模板构建和导出工具，增加[页序选择和逐格校对](references/sequence.md)。在生成演示稿前，将计划中的每个可直接抄录的数值绑定到指定证据的组名、取值和单位。生成后重新读取原生对象，检查计划和实际显示的数据是否一致。ledger.json 按稳定编号记录主张、绑定、证据页和字段散列，复跑时列出迁移、修改、新增、删除和预览文件变化。修改一处讲稿可先定位目标页，再查相邻转场，最终仍应检查完整导出件。

## 好效果

合成论文与模板固定，运行 examples/extensions.py 对正常输入和受控扰动做断言。详细测试条件见代码。正式增益由平台对照评估。

