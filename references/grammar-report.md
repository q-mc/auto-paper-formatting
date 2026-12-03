# 病句修改与修改报告

## 1. 病句修改边界

允许修改：

- 明显语法错误、成分残缺、搭配不当、语序混乱。
- 重复啰嗦、标点误用、中英文标点混用。
- 指代不清、长句断句、逻辑连接词误用。
- 不改变原意的学术表达润色。

禁止修改：

- 专业术语、公式、变量、数据、单位、引用编号和参考文献条目。
- 作者观点、实验结论、原始事实和图表数据。
- 代码、命令、URL、DOI、邮箱和文件名。
- 未经用户确认的实质性增删。

若原句存在事实或学术表达问题但无法仅凭文本判断，只在报告中提示，不擅自改写结论。

## 2. 修改流程

1. 读取论文正文和 `inspection.json`。
2. 可用 `lint-text` 输出重复标点、重复词语、中文间空格等基础疑似项，但它不能替代语义判断。
3. 逐段审查正文，区分正文、表格、公式、题注、参考文献和代码。
4. 每条修改生成一个 `edits.json` 对象：

```json
[
  {
    "id": "G001",
    "paragraph_index": 18,
    "old": "通过实验结果表明，该方法有效的提高了系统稳定性。",
    "new": "实验结果表明，该方法有效提高了系统稳定性。",
    "reason": "删除滥用的“通过”，修正“的/地”误用。",
    "category": "grammar"
  }
]
```

5. 运行精确替换：

```powershell
python scripts/paper_format.py apply-edits `
  --input 论文_自动排版.docx `
  --output 论文_自动排版_文字修订.docx `
  --edits edits.json `
  --changes-output grammar_changes.jsonl
```

6. 若出现 `*.failures.json`，说明 `old` 未在指定段落中完整匹配。应重新读取该段原文，修正 `old` 后重试；不要用模糊替换覆盖整段格式。

## 3. 修改记录格式

`changes.jsonl` 每行一条 JSON，建议字段：

```json
{
  "id": "F001",
  "category": "paragraph_format",
  "location": "paragraph:12",
  "before": "原格式摘要",
  "after": "新格式摘要",
  "reason": "按正文样式统一字体、字号和首行缩进",
  "status": "applied"
}
```

类别建议：

- `page_setup`：纸张、页边距、方向。
- `style`：样式定义。
- `paragraph_format`：段落格式。
- `figure_size`：图片尺寸。
- `table_layout`：表格布局。
- `formula_mathType`：MathType 公式插入或转换。
- `grammar`：病句和文字修改。
- `manual_review`：需要人工确认的事项。

## 4. 报告生成

汇总多个 JSONL 或 JSON 结果：

```powershell
python scripts/paper_format.py report `
  --changes format_changes.jsonl grammar_changes.jsonl mathtype_results.json `
  --output 论文排版修改报告.docx `
  --input 论文.原始备份.docx `
  --output-docx 论文_自动排版.docx `
  --journal "期刊名称"
```

报告必须让用户能逐项核对：

1. 原始论文和最终论文文件名。
2. 期刊或格式来源、检索日期。
3. 各类修改数量。
4. 每条修改的位置、修改前、修改后、原因和状态。
5. MathType 未完成项、图片清晰度、参考文献格式和其他人工复核项。

## 5. 交付要求

- 最终论文与修改报告分别通过 `present_files` 交付。
- 报告中的“修改前/修改后”应来自真实执行记录，不得虚构未执行的修改。
- 若某类修改未执行，应在报告中说明原因，例如缺少 MathType、期刊官网无法访问、公式需人工确认。
- 默认不开启 Word 修订模式；用户明确要求保留痕迹时再使用 Word 修订或批注流程。
