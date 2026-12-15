# 数据模式（outline.json / result.json / case 输入）

Agent 负责判断与填充，脚本负责校验与装配；字段名与形状不得改动。
所有路径在运行时写成绝对路径（`/app/output/...`、`/app/work/...`）。

## 1. case 输入（/input/case.json）

实际形状以运行时读到的为准，常见形态：

```json
{
  "case_id": "…",
  "materials": ["/input/paper.pdf", "/input/figures/"],
  "constraints": {
    "audience": "组会 | 答辩 | 评审 | 其他（读原文字段）",
    "duration_minutes": 10,
    "slide_count": 8,
    "template": "/input/template.pptx",
    "starting_deck": "/input/deck.pptx",
    "language": "zh | en"
  },
  "output_contract": {"字段名": "要求描述"}
}
```

- `output_contract` 可能是 dict、list，也可能不存在。存在时 result.json 必须逐字段镜像；
  答不了的字段保留键名、显式 `null`，并在 `null_reasons` 写一句原因。
- 不存在时使用本文 §3 的默认字段。
- 材料、模板、起始 deck 的路径要从 case.json 与 task.md 中实际读取，不按本文示例假设。
- 若同时给出 `template` 与 `starting_deck`，优先判断任务是"重建"还是"改编"：
  要求保留原页/只改指定页 → 走 `edit_deck.py`；否则用 `build_deck.py` 重建。

## 2. outline.json（Step 4 产出，Step 5 装配输入）

```json
{
  "case_id": "与 case.json 一致",
  "deck_title": "整册标题",
  "template": "/input/template.pptx",
  "max_slides": 10,
  "pages": [
    {
      "page_no": 1,
      "type": "title | section | content | two_content | picture | closing | backup",
      "role": "与 type 同义时可省略；two_column/comparison 等价 two_content",
      "layout": "Title and Content",
      "priority": "P0 | P1 | P2 | P3",
      "title": "本页唯一主张（一句话，可讲出口）",
      "subtitle": "仅 title/section/closing 页使用",
      "bullets": [
        {"level": 0, "text": "要点（≤2 行）", "bold": false},
        {"level": 1, "text": "子要点"}
      ],
      "figures": [
        {"path": "/app/work/figures/fig_p03_01.png",
         "caption": "图1 实验框架（来源：paper.pdf p.3 Fig.1）",
         "status": "available | missing",
         "locator": "paper.pdf p.3 Fig.1"}
      ],
      "evidence": [
        {"locator": "paper.pdf p.3 §2.1", "quote": "逐字引文（≤40 词）",
         "strength": "direct | indirect | inferred | gap"}
      ],
      "notes": "完整讲稿（口语化，含过渡句、数字读法、指图动作）",
      "qa": [{"q": "预期追问", "a": "口径一致的回答要点"}],
      "footer": "可选页脚文字"
    }
  ],
  "cut_log": [
    {"content": "被砍掉的内容", "reason": "为什么", "where": "backup 第 N 页 / 仅留在材料"}
  ]
}
```

字段约束（`build_deck.py` 硬校验）：

- 顶层必须有 `case_id`、`pages`；每页必须有 `title`。
- `layout` 必须从 `inspect_template.py` 的 manifest 抄写（版式名或索引），不得凭记忆编造。
- `priority`：P0=主张+核心证据，P1=背景/方法主干，P2=扩展结果，P3=礼节/延伸。
  超页数预算时按 P3→P2 把整页降为 backup（追加到附录），绝不静默删除。
- `evidence.strength` 四档：`direct`（原文直接支撑）、`indirect`（需一步推理）、
  `inferred`（由多个事实推断，需在 notes 说明）、`gap`（材料没有，页上标 `[证据缺口]`）。
- 数字、单位、样本量、图号必须能在 evidence 的 quote 或 locator 指向的源页中找到。

## 3. result.json（Step 7 终稿；Step 1 先写全 null 保底版）

```json
{
  "case_id": "…",
  "status": "running | complete | partial | failed_input | failed_render",
  "presentation": {
    "deck_path": "/app/output/deck.pptx",
    "pdf_path": "/app/output/previews/deck.pdf",
    "content_pages": 8,
    "backup_pages": 2,
    "template": {"path": "…", "sha256": "…", "adaptations": []},
    "layout_usage": [{"page": 1, "role": "title", "layout": "Title Slide", "selection": "role"}]
  },
  "page_evidence_map": [
    {"page": 1, "claim": "…", "locator": "paper.pdf p.2 §2", "quote": "…", "strength": "direct"}
  ],
  "speaker_notes": "每页备注已写入 pptx notes；此处为摘要或 notes/outline.md",
  "render_preview": {"pdf": "…", "status": "ok | unavailable", "render_gap": "…",
                     "pages": 10, "blank_pages": [], "fonts": []},
  "sources": [{"path": "…", "sha256": "…", "role": "paper | template | deck | figure"}],
  "cut_log": "与 outline.json 一致",
  "qa_prep": [{"page": 3, "q": "…", "a": "…"}],
  "uncertainty": ["证据缺口、OCR 未做、渲染不可用、页数压缩等"],
  "null_reasons": {"字段名": "未答原因（一句）"},
  "change_records": [{"step": "…", "change": "…", "why": "…"}]
}
```

补充字段（在契约允许时添加，否则用旁文件）：

- `template_inheritance`：每页实际版式、占位符使用、字号覆盖审计、硬编码字体/颜色计数；
- `consistency_scan`：`check_deck.py` 摘要与修复轮次；
- `evidence_verification`：`verify_evidence.py` 摘要；
- `edit_log`：改编模式下的对象级变更与未改动页证明。

## 4. 目录约定

- 工作区：`/app/work/`（manifest.json、materials_index.json、outline.json、build_report.json、check_report.json）
- 产物：`/app/output/`（result.json、deck.pptx、previews/、outline.md、evidence_map.json）
- Skill 根：`/skills/weekly-skill/`（脚本用 `python /skills/weekly-skill/scripts/...`）

## 5. 校验

```bash
python /skills/weekly-skill/scripts/check_result.py --result /app/output/result.json --case /input/case.json
```

退出码 0 才算契约通过；错误信息逐条修复后重跑。
