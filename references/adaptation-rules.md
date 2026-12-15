# 适配规则（映射 / 阶梯 / 字体颜色 / 图表 / 批量一致性）

本文给出可执行的数值与判据；脚本只执行其中可计算的部分，判断由 Agent 完成。
所有数值都是默认值，案例另有规定时以案例为准，并在 `change_records` 记录差异。

## 1. 内容角色 → 版式映射

`inspect_template.py` 为每个版式计算能力向量（`has_title` / `has_center_title` /
`has_subtitle` / `body_count` / `picture_count` / `has_footer` / `has_slidenum`），
并给出 `suggested_role_mapping`。选择顺序：

1. outline 页显式 `layout`（从 manifest 抄写）；
2. 角色映射的最高分版式；
3. 回退到第一个带标题的版式；
4. 回退到版式 0。

| 角色 | 最佳版式特征 | 备注 |
|-|-|-|
| title | center_title + subtitle | 封面：标题、副标题、汇报人/单位/日期 |
| section | center_title | 章节过渡页，可只写一句主张 |
| content | title + 1 个正文占位符 | 单栏论证页 |
| two_content | title + ≥2 个正文占位符 | 对比、方法/结果并列 |
| picture | title + 图片占位符 + 正文 | 图占主体，右侧或下方解释 |
| closing | center_title + subtitle | 结论/致谢/Q&A |

显式版式优先于角色映射；找不到时记录 `LAYOUT_NOT_FOUND` 并回退，不得编造版式名。
模板缺少某类版式时：图片走自由区域、正文走文本框，并记录 `NO_*_PLACEHOLDER` 警告。

## 2. 容量阶梯（装不下时的唯一合法顺序）

对每个正文占位符，按有效字号估算高度（`estimate_text_height_pt`，CJK 感知）：

1. **裁剪**：先删最深层级（level≥2）的要点，再删末尾 level-0 要点，至少保留 4 条；
2. **缩字号**：按比例缩小，但不得低于可读性地板；
3. **拆页**：仍溢出则 `needs_split=true`，由 Agent 把该页拆成两页后重跑。

字号地板（默认，pt）：标题 ≥20，正文 ≥14，图注/页脚 ≥10。
若模板本身的有效字号低于地板，先抬到地板（记录 `raise_font_to_floor`），再走阶梯。
禁止把字号压到地板以下硬塞；禁止删除证据引文来腾空间。

## 3. 字体与颜色

- **零硬编码**：装配脚本不写字体名、不写 RGB 颜色；唯一显式排版是字号阶梯，全部记录在
  `build_report.json` 的 `size_overrides_pt` / `size_raised_pt`。
- 字体来源：母版 `txStyles` → 版式占位符 `lstStyle` → 主题 `majorFont/minorFont`（含 `ea`）。
  中英文混排时以主题的 `ea` 字体渲染中文，不额外指定字体。
- 字号阶梯：标题 32/28，正文 24/20/18，图注 14/12，页脚 10（随模板缩放，保持层级差不小于 4pt）。
- 对比度：正文与背景对比度 ≥4.5:1，大字号（≥18pt 粗体）≥3:1。
  `check_deck.py` 的 `CONTRAST_LOW` 触发时，用 `build_deck.py --fix-contrast`
  以主题色（lt1/dk1/lt2/dk2）修复，不得写 srgb 颜色。
- 字体缺失：导出前用 `font-discovery` 确认主题字体已安装；缺失时记录替代字体与影响，
  不得声称"字体已嵌入"。PDF 字体检查看 `pdffonts` 的 embedded 列。

## 4. 图表适配

- 图片占位符：`insert_picture()` 居中裁切填充，保持纵横比；
- 自由区域：按原生纵横比 `fit`（等比缩放），多图并排时按槽位等分宽度；
- 显示纵横比与源图（含裁切）偏差 >3% 即 `IMAGE_DISTORTION`（error）；
- 图注格式统一：`图N 中文题注（来源：文件 p.页 Figure N）`；正文引用必须与图号一致；
- 矢量图优先保留 PDF/SVG 原件；位图分辨率不足时在 uncertainty 记录，不放大伪造；
- 缺图：写 `[图缺失] 题注（源：定位）`，不生成假图。

## 5. 批量一致性

整册统一以下项目，并在 `check_deck.py` 中逐页核对：

| 项目 | 规则 |
|-|-|
| 标题 | 位置、字号、加粗、对齐一致；每页一句主张，≤40 字为宜 |
| 正文 | 字号阶梯一致；层级缩进一致；行距 1.1–1.2 |
| 图注 | 位置（图下）、字号（≥10pt）、格式一致 |
| 页脚 | 文字、位置、字号一致；模板有 footer 占位符则继承 |
| 页码 | 每页都有，位置一致（右下），用真实 slidenum 字段 |
| 留白 | 页边距 ≥0.5in；正文不进入页脚/页码区域 |
| 配色 | 仅主题色；强调色不超过 2 种 |

批量处理后的完整性校验：页数、每页标题非空、备注非空、PDF 页数与 pptx 一致、
PNG 无空白页、图片无变形、无低于地板的字号。

## 6. 导出渲染

- pptx → PDF 用 LibreOffice（`soffice --headless --convert-to pdf`）；
- PDF → PNG 用 `pdftoppm -r 110`（或 PyMuPDF），再拼 contact sheet 供逐页目检；
- 记录：PDF 页数、字体嵌入情况、空白页、渲染耗时、渲染器版本；
- 渲染不可用时如实写 `render_preview.status: "unavailable"` + `render_gap`，
  不得用截图冒充 PDF，也不得声称"已检查导出效果"。

## 7. 时长与页数

- 经验值：60–75 秒/页；案例给了 `duration_minutes` 时按 `页数 ≈ 时长/1.1` 估算，
  再服从 `slide_count` 上限；
- 超预算时按 P3→P2 降级为 backup（附录），不删 P0/P1；
- 每页讲稿 60–120 字，含过渡句；问答预案 1–3 条。
