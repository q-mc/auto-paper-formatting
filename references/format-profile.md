# 格式配置说明

`paper_format.py` 使用 JSON 配置驱动排版。不要把期刊要求只留在自然语言里；应先整理成 `format_profile.json`，再执行脚本。

## 1. 配置来源优先级

1. 用户明确提供的格式要求文件、模板 DOCX/DOTX、样刊或期刊官方投稿指南。
2. 用户指定期刊的官方网站、官方投稿系统或官方模板。
3. 期刊官方模板中的样式、页面设置和示例论文。
4. 通用学术论文默认值。

官方资料与用户要求冲突时，以用户明确要求为准；若用户要求与期刊官方规则冲突，先向用户说明并确认，不擅自选择。

## 2. 顶层结构

```json
{
  "schema_version": "1.0",
  "journal": {
    "name": "期刊全称",
    "source_urls": ["https://官方投稿指南地址"],
    "retrieved_at": "2026-12-03T19:00:00+08:00",
    "notes": "来源版本、页码或人工核对说明"
  },
  "page": {},
  "styles": {},
  "paragraph_rules": {},
  "role_overrides": {},
  "figures": {},
  "tables": {},
  "formulas": {},
  "report": {}
}
```

## 3. 页面字段

| 字段 | 单位 | 说明 |
|---|---:|---|
| `width_cm` / `height_cm` | cm | 纸张宽高；A4 为 21.0 × 29.7 |
| `orientation` | 字符串 | `portrait` 或 `landscape` |
| `margin_top_cm` 等 | cm | 上下左右页边距 |
| `header_distance_cm` | cm | 页眉距边界 |
| `footer_distance_cm` | cm | 页脚距边界 |

## 4. 样式字段

`styles` 支持以下角色：

- `normal`：正文。
- `title`：论文标题。
- `author`：作者、单位、通讯作者信息。
- `abstract`：中文或英文摘要。
- `keywords`：关键词。
- `heading1` / `heading2` / `heading3`：各级标题。
- `caption`：图题、表题。
- `reference`：参考文献条目。
- `table`：表格单元格文字。

每个样式常用字段：

```json
{
  "font_cn": "宋体",
  "font_en": "Times New Roman",
  "size_pt": 12,
  "bold": false,
  "italic": false,
  "line_spacing": 1.5,
  "space_before_pt": 0,
  "space_after_pt": 0,
  "alignment": "justify",
  "first_line_chars": 2,
  "hanging_indent_chars": 2
}
```

`alignment` 只接受 `left`、`center`、`right`、`justify`。`first_line_chars` 表示首行缩进字符数；`hanging_indent_chars` 用于参考文献悬挂缩进。

## 5. 段落识别规则

`paragraph_rules` 中可配置正则：

```json
{
  "title": {"max_index": 4},
  "abstract": ["^摘\\s*要[:：]?", "^Abstract\\b"],
  "keywords": ["^关\\s*键\\s*词[:：]?", "^Key\\s*words?\\b"],
  "heading1": ["^第[一二三四五六七八九十百零0-9]+[章部分]", "^\\d+\\s+[^\\d]"],
  "heading2": ["^\\d+\\.\\d+\\s+"],
  "heading3": ["^\\d+\\.\\d+\\.\\d+\\s+"],
  "caption": ["^(图|表|Fig\\.?|Figure|Table)\\s*\\d+"],
  "reference": ["^参考文献\\s*$", "^References\\s*$"]
}
```

自动识别不可靠时，使用 `role_overrides` 按 `inspect` 输出的段落索引强制指定：

```json
{
  "role_overrides": {
    "0": "title",
    "1": "author",
    "2": "abstract",
    "3": "keywords"
  }
}
```

## 6. 图表与公式配置

```json
{
  "figures": {
    "max_width_cm": 14.5,
    "max_height_cm": 20.0,
    "center": true,
    "keep_ratio": true,
    "shrink_only": true
  },
  "tables": {"center": true, "apply_cell_font": true},
  "formulas": {
    "engine": "MathType",
    "insert_mode": "toggle_tex",
    "marker_prefix": "@@MATH:",
    "display_numbering": "right",
    "require_mathType": true
  }
}
```

公式必须走 MathType。若本机没有 MathType，不得把 Word 原生公式、图片公式或纯文本公式标记为已完成。

## 7. 生成与校验

```powershell
python scripts/paper_format.py init-profile --output format_profile.json --journal "期刊名称"
python scripts/paper_format.py extract-template --template 期刊模板.docx --output format_profile.json
python scripts/paper_format.py inspect --input 论文.docx --output inspection.json
```

执行排版前必须人工或由 Agent 核对：纸张、页边距、正文字号、标题层级、摘要关键词、图表题注、参考文献、公式引擎和报告文件。
