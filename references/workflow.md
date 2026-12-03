# 自动排版执行流程

## 0. 先遵守 Word 技能要求

本技能处理 DOCX 论文时，先读取 `word/SKILL.md`，并按当前环境读取对应编辑流程：

- 本地 Windows 代码模式：读取 `word/references/workflows/local-docx-editing.md` 和 `windows-compat.md`。
- 附件模式：读取 `word/references/workflows/docx-editing.md`。
- Canvas 模式：按 Word 技能路由读取 Canvas 流程。

若输入是 `.doc`，先用 Word 技能的 `doc2docx.py` 转为 `.docx`。PDF、图片或纯文本格式要求只能作为格式依据，不能直接当作可编辑论文底稿。

## 1. 盘点输入并确定模式

必须确认三类输入：

1. 待排版论文：`.docx` 或可转换的 `.doc`。
2. 格式依据：用户给出的要求文本、模板 DOCX/DOTX、样刊 PDF，或期刊名称。
3. 输出要求：排版后 DOCX、修改报告、是否保留原稿备份。

两种主模式：

- **要求/模板模式**：用户给了格式要求或模板。优先解析用户材料；模板 DOCX 可用 `extract-template` 提取初始配置。
- **期刊模式**：用户只给期刊名。先按 `journal-research.md` 检索官方投稿指南，生成带来源 URL 和检索日期的 `format_profile.json`。

若期刊名存在多个同名刊物、官方指南无法访问、模板与文字要求冲突，先向用户确认，不编造期刊参数。

### 1.1 上传论文后的期刊选择窗口

用户上传论文且没有明确指定期刊时，必须先查询内置期刊库并弹出选择窗口：

```powershell
python scripts/journal_library.py select-options --query "标题 摘要 关键词 学科" --limit 4
```

随后使用 `interaction.ask` 展示最多 4 个候选；用户可自由输入库外期刊。选择内置期刊后记录 `journal_id`，并在第 3 节用 `init-profile` 生成配置。库外期刊按 `journal-research.md` 联网核实，不得凭记忆补全参数。

## 2. 备份并检查论文结构

所有修改前保留原稿副本，例如 `论文.原始备份.docx`。然后运行：

```powershell
python scripts/paper_format.py inspect --input 论文.docx --output inspection.json
```

检查内容包括：

- 分节、纸张、页边距。
- 段落索引、样式、对齐、字体、字号、行距。
- 表格、内嵌图片、OMML 公式、OLE 对象数量。
- 标题、摘要、关键词、图表题注、参考文献是否可识别。

`inspection.json` 中的 `paragraph_index` 是后续 `role_overrides` 和病句替换的定位依据。

## 3. 形成格式配置

### 3.0 从内置期刊库生成

```powershell
python scripts/journal_library.py init-profile --journal-id ieee-tpel --output format_profile.json
```

生成后必须检查 `journal.source_urls`、`retrieved_at`、`verification_status` 和 `journal_library.manual_review`。若状态不是 `official_page_fetched`，执行排版前应重新抓取官方指南或下载模板复核。

### 3.1 空白配置

```powershell
python scripts/paper_format.py init-profile --output format_profile.json --journal "期刊名称"
```

### 3.2 从模板提取

```powershell
python scripts/paper_format.py extract-template --template 期刊模板.docx --output format_profile.json
```

模板提取只作为初稿。必须继续核对官方要求或用户文字要求，尤其是：

- 纸张和页边距。
- 正文、标题、摘要、参考文献字号。
- 行距、段前段后、首行缩进。
- 图表题注位置和编号。
- 公式编号、页眉页脚、页码和参考文献格式。

### 3.3 人工/Agent 补全

把格式要求整理进 `format_profile.json`。对自动识别错误的段落使用 `role_overrides`，不要靠猜改全文样式。

## 4. 执行确定性排版

```powershell
python scripts/paper_format.py apply-profile `
  --input 论文.docx `
  --output 论文_自动排版.docx `
  --profile format_profile.json `
  --changes-output format_changes.jsonl
```

脚本会完成：

- 页面尺寸、方向、页边距、页眉页脚距离。
- Normal/Title/Heading/Caption 等样式字体。
- 正文、标题、摘要、关键词、题注、参考文献的段落格式。
- 图片等比缩放、居中，避免超出版心。
- 表格居中与单元格字体统一。

脚本不删除正文、不重写学术观点、不改变引用编号和数据。

## 5. 图表与版面美化

按 `mathtype-figures.md` 处理：

- 图片只做等比缩放、居中、必要时调整段落位置；不得裁剪关键信息。
- 图题位于图下方，表题位于表上方；编号与正文引用保持一致。
- 表格优先使用三线表或期刊指定表格样式；不擅自合并单元格。
- 若图片分辨率不足，只提示用户替换高清图，不伪造清晰度。
- 浮动图片位置异常时，先检查是否遮挡文字；无法安全移动时在报告中列为人工复核项。

## 6. 公式必须使用 MathType

按 `mathtype-figures.md` 执行。公式处理顺序：

1. 盘点现有公式：MathType OLE 对象、Word 原生 OMML、图片公式、纯文本公式。
2. 对需要新增或替换的公式生成 `equations.json`，包含 `id`、`marker`、`latex`、`mode`。
3. 在论文中插入唯一标记，例如 `@@MATH:E001@@`。
4. 运行 `scripts/mathtype_insert.ps1`，由 Word COM 调用 MathType。
5. 打开生成文档目视检查公式、上下标、分式、编号和对齐。

MathType 不可用、宏无法调用或公式需要人工录入时，必须明确报告“未完成 MathType 插入”，不得把普通文本、Word 原生公式或图片公式冒充 MathType 公式。

## 7. 病句与文字修改

按 `grammar-report.md` 执行：

1. 先读取论文正文和 `inspection.json`，区分正文、公式、代码、参考文献、图表标题。
2. 只修改明显病句、冗余、标点、搭配和指代不清；不改变专业含义、数据、引用和专有名词。
3. 生成 `edits.json`，每条包含 `paragraph_index`、`old`、`new`、`reason`。
4. 运行 `apply-edits` 精确替换并生成 `grammar_changes.jsonl`。
5. 对无法在段落 run 中定位的修改，记录失败原因，不强制覆盖。

参考文献条目、公式内部、代码块、表格数据和引用标记默认不做语言润色，除非用户明确要求。

## 8. 生成修改报告

汇总格式、图表、公式、病句和人工复核记录：

```powershell
python scripts/paper_format.py report `
  --changes format_changes.jsonl grammar_changes.jsonl mathtype_results.json `
  --output 论文排版修改报告.docx `
  --input 论文.原始备份.docx `
  --output-docx 论文_自动排版.docx `
  --journal "期刊名称"
```

报告至少包含：

- 原始文件、输出文件、期刊或格式来源、生成时间。
- 各类修改数量统计。
- 每条修改的位置、修改前、修改后、原因和状态。
- MathType 未完成项、图片清晰度、需人工确认的期刊细节。

## 9. 最终交付

交付两个核心文件：

1. `论文_自动排版.docx`。
2. `论文排版修改报告.docx`。

如用户要求保留修改痕迹，可额外在 Word 中开启修订或另存带批注版本；默认不擅自开启修订。最终回复保持简短，说明输出文件、未完成项和需要用户人工确认的内容。

## 10. 失败处理

- DOCX 损坏：先用 Word 技能的读取/转换流程修复或另存，不直接覆盖原稿。
- 脚本缺依赖：安装 `python-docx`；PowerShell 脚本依赖本机 Word COM 和 MathType。
- 期刊资料不足：列出已检索来源和缺失字段，请求用户提供官方模板或投稿指南。
- MathType 缺失：保留公式标记和清单，提示安装/启用 MathType，不使用替代引擎冒充。
- 替换失败：查看 `*.failures.json`，改用 Word 技能流程或人工修改。
