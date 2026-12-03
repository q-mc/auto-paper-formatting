---
name: auto-paper-formatting
description: 自动排版论文与学术 Word 文档。用户要求按给定格式要求、DOCX 模板或期刊名称修改论文格式，或要求统一字体字号、页边距、标题层级、摘要关键词、图表题注、参考文献、调整图片大小位置、用 MathType 插入公式、修改病句并生成修改报告时使用。内置主流期刊排版库和上传论文后的期刊选择窗口，支持 DOCX 论文排版、期刊官方投稿指南检索、MathType 公式插入流程、图表版面美化、精确文字修订和 DOCX 修改记录报告。
---

# 自动排版

本技能用于论文 DOCX 的格式规范化、期刊模板适配、MathType 公式处理、图表版面调整、病句修订和修改报告生成。技能内部 ID 为 `auto-paper-formatting`，展示名称为“自动排版”。

## 一、触发与边界

适用于：

- 用户提供论文 DOCX 和格式要求，要求按要求排版。
- 用户提供论文 DOCX 和格式模板，要求套用模板。
- 用户只提供期刊名称，要求按该期刊投稿规范修改。
- 用户上传论文后，要求先弹出期刊选择窗口再排版。
- 用户要求调整图片大小、位置、题注、表格和公式编号。
- 用户要求公式使用 MathType 插入。
- 用户要求修改病句并生成修改内容报告。

不适用于：

- 只要求生成全新论文内容而不处理已有 DOCX 排版。
- 明确要求交付 PDF、飞书文档或在线文档。
- 要求使用 Word 原生 OMML、图片公式或纯文本公式替代 MathType。

处理 DOCX 前，先读取 `word/SKILL.md`，并按当前环境读取 Word 技能对应的本地编辑或附件编辑流程。输入为 `.doc` 时，先用 Word 技能的 `doc2docx.py` 转换为 `.docx`。

## 二、强制工作流

### 1. 盘点输入

确认并记录：

1. 待排版论文路径。
2. 格式要求文件、模板文件、样刊或期刊名称。
3. 输出目录；最终文件默认放入当前主项目目录，不写入技能源码目录。
4. 是否需要保留原稿备份、修订痕迹和修改报告。

没有论文文件时，不开始排版；没有格式依据且期刊名称无法唯一确定时，先向用户追问。

### 2. 备份并检查论文

所有修改前复制原稿为 `论文.原始备份.docx`。运行：

```powershell
python scripts/paper_format.py inspect --input "论文.docx" --output "inspection.json"
```

重点检查段落索引、样式、页面设置、表格、图片、OMML 公式、OLE 对象和参考文献结构。

### 3. 期刊选择窗口（上传论文后强制）

若用户已经明确指定期刊名称、格式要求文件或 DOCX/DOTX 模板，可跳过选择窗口；否则必须在检查论文后、生成最终配置前弹出选择窗口。

先根据论文标题、摘要、关键词和学科生成候选：

```powershell
python scripts/journal_library.py select-options --query "论文标题 摘要 关键词 学科" --limit 4
```

然后调用 `interaction.ask`：

- 问题标题使用“请选择目标期刊”。
- 选项来自脚本输出的 `label` 和 `description`，最多 4 项。
- 若候选中没有目标期刊，允许用户自由输入期刊全称；不要伪造“其他”选项。
- 用户选择后，记录期刊 ID、期刊全称、来源 URL、检索日期和选择时间。

若用户输入的期刊不在内置库中，按 `references/journal-research.md` 检索官方投稿指南、官方模板和示例论文；禁止编造期刊参数。核实后可把条目补充到 `references/journals/journal_profiles.json`，并运行：

```powershell
python scripts/journal_library.py validate-library
```

内置期刊库覆盖 IEEE TPEL、IEEE Access、IEEE Transactions 家族、Applied Energy、Applied Intelligence、Nature Communications、Scientific Reports、MDPI Energies、电子与信息学报、电工技术学报、自动化学报、CSEE JPES、中国电机工程学报等主流期刊/期刊家族。该库是初始候选库，不代表穷尽所有期刊；正式投稿前仍必须以期刊官网和官方模板为准。

### 4. 建立格式配置

根据输入选择模式：

- **期刊库模式**：用户从窗口选择内置期刊后，直接生成配置：

```powershell
python scripts/journal_library.py init-profile `
  --journal-id "ieee-tpel" `
  --output "format_profile.json"
```

- **要求/模板模式**：解析用户提供的文字要求、DOCX/DOTX 模板或样刊。模板可先提取初始配置：

```powershell
python scripts/paper_format.py extract-template --template "期刊模板.docx" --output "format_profile.json"
```

- **期刊联网模式**：按 `references/journal-research.md` 检索期刊官方投稿指南、官方模板和示例论文，记录来源 URL、检索日期和未确认字段。禁止编造期刊参数。

也可生成空白配置：

```powershell
python scripts/paper_format.py init-profile --output "format_profile.json" --journal "期刊名称"
```

配置字段和正则规则见 `references/format-profile.md`。自动识别错误时，用 `role_overrides` 按 `inspection.json` 的段落索引强制指定角色。

### 5. 执行格式排版

```powershell
python scripts/paper_format.py apply-profile `
  --input "论文.docx" `
  --output "论文_自动排版.docx" `
  --profile "format_profile.json" `
  --changes-output "format_changes.jsonl"
```

脚本负责页面、样式、段落、图片等比缩放、表格居中和基础字体统一。`page.columns` 可设置单栏或双栏；`page.clear_headers_footers=true` 可清空页眉页脚和页码域。脚本不得删除正文、改变数据、引用编号或学术观点。

### 6. 处理图表版面

按 `references/mathtype-figures.md` 执行：

- 图片保持比例；超出版心、栏宽或页面高度时必须缩小，分辨率足够且尺寸偏小时可在放大上限内适度放大，不裁剪坐标轴、图例、标注和数据。
- 内嵌图片段落居中、清除首行缩进、统一段间距，并尽量与图题同页；位置调整只做安全的对齐、间距和等比缩放。
- 图题一般在图下，表题一般在表上；题注编号与正文引用一致。
- 表格优先采用期刊要求的三线表或指定样式，不擅自合并单元格。
- 复杂浮动对象、分栏和文本框无法安全自动移动时，只缩放不强行移位，并列入人工复核。

### 7. 用 MathType 处理公式

公式必须使用 MathType。先为新增或替换公式生成 `equations.json`，在论文中放置唯一标记，然后运行：

```powershell
powershell -ExecutionPolicy Bypass -File scripts/mathtype_insert.ps1 `
  -Document "论文_自动排版.docx" `
  -Equations "equations.json" `
  -Output "mathtype_results.json"
```

可先使用 `-WhatIf` 检查公式清单。MathType 未安装、插件未加载、宏调用失败或需要人工录入时，必须在报告中标记为未完成，不得用 Word 原生公式、图片或纯文本冒充 MathType 公式。详细规则见 `references/mathtype-figures.md`。

### 8. 修改病句

先审查正文，排除公式、代码、参考文献、表格数据、URL、DOI 和引用标记。生成 `edits.json`，每条包含 `paragraph_index`、`old`、`new`、`reason`、`category`，然后执行：

```powershell
python scripts/paper_format.py apply-edits `
  --input "论文_自动排版.docx" `
  --output "论文_自动排版_文字修订.docx" `
  --edits "edits.json" `
  --changes-output "grammar_changes.jsonl"
```

替换失败时查看 `*.failures.json`，重新读取原文并修正 `old`，不得用模糊替换覆盖整段格式。修改边界和记录格式见 `references/grammar-report.md`。

### 9. 生成修改报告

汇总真实执行记录：

```powershell
python scripts/paper_format.py report `
  --changes "format_changes.jsonl" "grammar_changes.jsonl" "mathtype_results.json" `
  --output "论文排版修改报告.docx" `
  --input "论文.原始备份.docx" `
  --output-docx "论文_自动排版.docx" `
  --journal "期刊名称"
```

报告必须包含原始文件、最终文件、格式来源、生成时间、分类统计、修改前/修改后、原因、状态，以及 MathType、图片清晰度、参考文献等人工复核项。

### 10. 交付

通过 `present_files` 交付最终论文和修改报告。最终回复简短说明输出文件、未完成项和需要用户确认的内容；不要在回复中展开全部修改明细。

## 三、资源索引

- `references/workflow.md`：完整端到端流程、失败处理和命令汇总。
- `references/format-profile.md`：JSON 配置字段、样式角色和段落识别规则。
- `references/journal-research.md`：期刊官方资料检索、来源记录和核对清单。
- `references/journals/journal_profiles.json`：内置主流期刊排版要求和保守配置。
- `references/mathtype-figures.md`：MathType 插入、公式清单、图表和题注规则。
- `references/grammar-report.md`：病句修改边界、编辑清单和报告格式。
- `scripts/paper_format.py`：检查、配置、排版、文本替换、记录和报告脚本。
- `scripts/journal_library.py`：期刊搜索、选择窗口候选生成和期刊配置生成。
- `scripts/mathtype_insert.ps1`：Windows Word COM 调用 MathType 的辅助脚本。
- `assets/format_profile.example.json`：格式配置示例。
- `assets/edits.example.json`：病句替换清单示例。
- `assets/equations.example.json`：MathType 公式清单示例。
- `assets/changes.example.jsonl`：修改记录示例。
- `README.md`：GitHub 仓库使用说明、安装方式和命令示例。

## 四、硬性规则

1. 不编造期刊格式参数；期刊模式必须保留官方来源 URL 和检索日期。
2. 用户上传论文且未指定期刊时，必须先给用户选择窗口；不得擅自替用户确定目标期刊。
3. 不覆盖原稿；默认另存为新 DOCX，并保留备份。
4. 公式必须按用户要求走 MathType；环境不满足时明确报告阻塞，不替代。
5. 病句修改只做最小必要改动，不改变专业含义、数据、引用和结论。
6. 图片只能安全缩放和排版，不得裁剪关键信息或伪造清晰度。
7. 所有报告内容必须来自真实执行记录，不得虚构未执行的修改。
8. 技能源码、脚本和示例保留在本目录；实际论文和报告输出到用户项目目录。
9. 不在技能源码或 GitHub 仓库中保存用户密码、Token、论文原稿、备份或运行产物。
