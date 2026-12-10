# academic-ppt-adapt

Agentic Science Playground 题目「学术 PPT 模板与格式适配」（`ppt-710fbc72`）的参赛作品：一个可被 Agent 加载的 Skill，把论文/研究材料套进指定的 PPT 模板。

## 产出

- 可继续编辑的 `deck.pptx`（每页绑定模板自带版式，或克隆模板示例页）
- 与 pptx 逐页一致的 `deck.pdf` 和 `png/slide-NNN.png`
- 逐页证据映射与逐页版式变更记录（`result.json`、`changelog.json`）

## 使用

入口是 [SKILL.md](SKILL.md)：

```bash
python scripts/inspect_case.py --input-dir /input --out WORK --template 模板.pptx
python scripts/extract_assets.py --input-dir /input --out WORK
# Agent 阅读材料后写出 content_plan.json（字段见 references/content-plan.md）
python scripts/run_pipeline.py --template 模板.pptx --plan content_plan.json --out OUT --work WORK
```

可复现的最小示例见 [examples/example.md](examples/example.md)：

```bash
python examples/make_demo_inputs.py --out demo_inputs
python scripts/run_pipeline.py --template demo_inputs/template.pptx --plan demo_inputs/content_plan.json --out demo_output --work demo_work
```

依赖：Python 3.8+ 与 `python-pptx`；`PyMuPDF`/poppler、LibreOffice（Windows 上可用 PowerPoint）、matplotlib 仅用于可选功能或示例。

## 说明

- 题目说明、方法、实测记录与已知限制见 [SUBMISSION.md](SUBMISSION.md)；版式规则与异常处理见 [references/rules.md](references/rules.md)。
- `examples/` 中的模板、图表与计划全部是示例，不是测评案例或测评结果。
