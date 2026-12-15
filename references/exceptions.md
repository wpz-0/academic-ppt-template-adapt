# 异常码与处置

原则：能自动补偿的补偿并记录；不能的显式落进 `result.json` 的
`uncertainty` / `null_reasons`，绝不静默吞掉，也不编造内容。

## 输入类

| 码 | 含义 | 处置 |
|-|-|-|
| `CASE_JSON_UNREADABLE` | case.json 读不了 | result.json 写 `status: failed_input` + 原因，停止 |
| `TEMPLATE_NOT_FOUND` / `TEMPLATE_MISSING` | 模板路径不存在 | 记录；用默认模板保底并标注 `template.source=default` |
| `TEMPLATE_UNREADABLE` | pptx 损坏/加密 | 换案例内其他 pptx；否则默认模板 + uncertainty |
| `STARTING_DECK_MISSING` | 起始 deck 缺失 | 改走新建模式，记录原因 |
| `PDF_NOT_FOUND` | 论文路径不存在 | 记录；不得凭领域常识补写内容 |
| `LOW_TEXT_LAYER` | PDF 文字层极少（扫描件） | 用 OCR（若有）后重跑；否则标注未核验 |
| `UNSUPPORTED_TYPE` | 未知材料格式 | 记录并跳过该文件 |

## 模板类

| 码 | 含义 | 处置 |
|-|-|-|
| `NO_TITLE_PLACEHOLDER` | 版式无标题占位符 | 标题写入文本框，记录 adaptation |
| `NO_BODY_PLACEHOLDER` | 版式无正文占位符 | 正文写入文本框，记录 adaptation |
| `NO_PICTURE_PLACEHOLDER` | 版式无图片占位符 | 图片走自由区域，保持纵横比 |
| `NO_LAYOUT_FOR_ROLE` | 无匹配角色的版式 | 回退第一个带标题版式/版式 0，记录 |
| `LAYOUT_NOT_FOUND` | outline 指定的版式不存在 | 回退角色映射，记录；修 outline 后重跑 |
| `TINY_BODY_PLACEHOLDER` | 正文框高度 <0.8in | 少写内容或改版式；记录 |
| `TEMPLATE_ANOMALY` | 模板缺页脚/页码等 | 用统一 furniture 补齐，记录 |

## 装配类

| 码 | 含义 | 处置 |
|-|-|-|
| `NEEDS_SPLIT` | 地板字号下仍装不下 | Agent 拆成两页（按论证单元拆），重跑 |
| `TITLE_TOO_LONG` | 标题估算 >2 行 | 缩短标题或拆副标题 |
| `BULLETS_OMITTED_PICTURE_LAYOUT` | 图片版式旁无空间放要点 | 精简要点或改用 content 版式；记录 |
| `IMAGE_FILE_MISSING` | 声明 available 但文件不存在 | 画 `[图缺失]` 标记，不造假图 |
| `IMAGE_UNREADABLE` | 图片损坏 | 同上，记录 |
| `PICTURE_INSERT_FAILED` | 占位符插入失败 | 改走自由区域；记录 |
| `IMAGE_DISTORTION` | 显示纵横比偏差 >3% | 重新按原生纵横比插入 |
| `FONT_SIZE_FLOOR` | 字号低于地板 | 抬到地板并裁剪/拆页，不得继续缩小 |
| `OVERFLOW_EST` | 估算溢出 | 删要点/降层级/拆页，重跑 |
| `CONTRAST_LOW` | 对比度 <4.5:1 | `--fix-contrast` 用主题色修复 |

## 渲染类

| 码 | 含义 | 处置 |
|-|-|-|
| `RENDERER_MISSING` | 找不到 LibreOffice | `render_preview.status: unavailable` + gap |
| `CONVERSION_FAILED` | 转换失败 | 记录 stderr 摘要；保留 pptx |
| `PDF_PAGE_MISMATCH` | PDF 页数 ≠ 幻灯片数 | 重新导出 |
| `PDF_FONT_SUBSTITUTION` | 字体未嵌入/被替换 | 安装字体或记录替代；不声称已嵌入 |
| `BLANK_PAGE` | 渲染页几乎全白 | 检查白字/缺内容，修复后重渲 |

## 契约类

| 码 | 含义 | 处置 |
|-|-|-|
| `MISSING_CONTRACT_FIELD` | 缺契约字段 | 补字段；答不了写 null + null_reasons |
| `NULL_WITHOUT_REASON` | null 无原因 | 补 null_reasons |
| `CASE_ID_MISMATCH` | case_id 不一致 | 改成 case.json 的值 |
| `EVIDENCE_MAP_EMPTY` | 无页级证据 | 每页补 locator + quote |
| `SOURCE_FILE_MISSING` | 引用文件不存在 | 修正路径或删除该来源记录 |

## 部分完成的表达

`status` 只用以下值，并在 `uncertainty` 写清残留项：

- `complete`：契约字段全部有值，检查全部通过；
- `partial`：主结果可用，但有未通过项（列出）；
- `failed_input`：输入不可用，未产出主结果；
- `failed_render`：pptx 可用但导出失败；
- `running`：过程态，提交前不得保留。
