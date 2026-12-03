# 自动排版（auto-paper-formatting）

一个面向学术论文 DOCX 的 Doubao/豆包 Agent Skill。它可以按用户给定格式要求、DOCX 模板或期刊名称排版论文，支持期刊选择窗口、IEEE/Elsevier/Springer/Nature/MDPI/中文核心期刊候选库、图表安全缩放、MathType 公式流程、病句精确修订和 DOCX 修改报告。

## 功能

- 上传论文后，若用户未指定期刊，自动生成候选并通过交互窗口让用户选择。
- 内置主流期刊/期刊家族排版要求与保守配置：
  - IEEE TPEL、IEEE Access、IEEE Transactions 家族；
  - Applied Energy、Applied Intelligence；
  - Nature Communications、Scientific Reports；
  - MDPI Energies；
  - 电子与信息学报、电工技术学报、自动化学报、CSEE JPES、中国电机工程学报。
- 支持按用户文字要求、DOCX/DOTX 模板或联网检索的期刊指南生成 `format_profile.json`。
- 统一页面、样式、标题、摘要、关键词、题注、参考文献、表格和图片格式。
- 图片只做等比缩放和居中，不裁剪坐标轴、图例、标注或数据。
- 公式优先走 MathType；本机缺少 MathType 时明确标记人工处理，不用 OMML、图片或纯文本冒充。
- 病句修改采用精确字符串替换，保留原稿格式，不做模糊整段覆盖。
- 汇总真实 JSONL/JSON 执行记录，生成 DOCX 修改报告。

## 目录结构

```text
auto-paper-formatting/
├── SKILL.md                         # Skill 主流程与硬性规则
├── README.md                        # GitHub 使用说明
├── requirements.txt                  # Python 依赖
├── references/
│   ├── workflow.md                  # 端到端流程
│   ├── format-profile.md            # format_profile.json 字段说明
│   ├── journal-research.md          # 期刊官方资料检索规则
│   ├── journals/
│   │   ├── journal_profiles.json    # 内置期刊库
│   │   └── README.md                # 期刊库维护说明
│   ├── mathtype-figures.md          # MathType 与图表规则
│   └── grammar-report.md             # 病句修改与报告规则
├── scripts/
│   ├── paper_format.py              # 检查、排版、替换、报告
│   ├── journal_library.py           # 期刊搜索、选择候选、配置生成
│   └── mathtype_insert.ps1          # Windows Word COM + MathType 辅助脚本
└── assets/
    ├── format_profile.example.json
    ├── edits.example.json
    ├── equations.example.json
    └── changes.example.jsonl
```

## 安装

### 方式一：放入豆包用户技能目录

将整个 `auto-paper-formatting` 文件夹复制到：

```text
Windows:
C:\Users\<用户名>\AppData\Local\Doubao\User Data\Default\.doubao\agent_mode\workspace\.user_skills\auto-paper-formatting

macOS/Linux:
~/.doubao/agent_mode/workspace/.user_skills/auto-paper-formatting
```

重启豆包或重新加载技能后，在对话中上传论文并说“使用自动排版”即可。

### 方式二：从 GitHub 克隆

```powershell
git clone https://github.com/q-mc/auto-paper-formatting.git
```

然后把克隆目录复制或软链接到上述 `.user_skills` 目录。

### Python 依赖

```powershell
python -m pip install -r requirements.txt
```

核心依赖为 `python-docx`。MathType 自动插入还需要：

- Windows 操作系统；
- 已安装 Microsoft Word；
- 已安装并正确加载 MathType Word 插件。

没有 MathType 时，技能仍可完成版式、图表、文字和报告流程，但公式会在报告中标记为 `manual_required`。

## 在豆包中使用

1. 上传 `.docx` 论文。
2. 输入例如：
   - “按照 IEEE TPEL 模板修改”；
   - “使用自动排版，期刊选 IEEE Access”；
   - “按我给的格式要求排版”；
   - “上传论文后让我选择期刊”。
3. 若没有明确期刊，技能会先查询期刊库并弹出选择窗口。
4. 选择期刊后，技能会备份原稿、检查结构、生成配置、执行排版、处理病句并生成修改报告。
5. 最终交付排版后的 DOCX 和修改报告 DOCX。

## 命令行使用

以下命令均在技能根目录或使用脚本绝对路径执行。

### 1. 检查论文结构

```powershell
python scripts/paper_format.py inspect --input "论文.docx" --output "inspection.json"
```

### 2. 搜索期刊并生成选择窗口候选

```powershell
python scripts/journal_library.py select-options --query "电力电子 STM32 智能拐杖" --limit 4
```

输出可直接交给 Agent 的 `interaction.ask` 作为选项。

### 3. 从期刊库生成配置

```powershell
python scripts/journal_library.py init-profile --journal-id "ieee-tpel" --output "format_profile.json"
```

查看期刊完整条目：

```powershell
python scripts/journal_library.py show --journal-id "ieee-tpel"
```

校验期刊库：

```powershell
python scripts/journal_library.py validate-library
```

### 4. 执行排版

```powershell
python scripts/paper_format.py apply-profile `
  --input "论文.docx" `
  --output "论文_自动排版.docx" `
  --profile "format_profile.json" `
  --changes-output "format_changes.jsonl"
```

### 5. 病句精确修订

先准备 `edits.json`，每条包含 `paragraph_index`、`old`、`new`、`reason`、`category`：

```powershell
python scripts/paper_format.py apply-edits `
  --input "论文_自动排版.docx" `
  --output "论文_自动排版_文字修订.docx" `
  --edits "edits.json" `
  --changes-output "grammar_changes.jsonl"
```

### 6. MathType 公式清单试运行

```powershell
powershell -ExecutionPolicy Bypass -File scripts/mathtype_insert.ps1 `
  -Document "论文_自动排版.docx" `
  -Equations "equations.json" `
  -WhatIf
```

真实插入时去掉 `-WhatIf` 并指定 `-Output "mathtype_results.json"`。

### 7. 生成修改报告

```powershell
python scripts/paper_format.py report `
  --changes "format_changes.jsonl" "grammar_changes.jsonl" "mathtype_results.json" `
  --output "论文排版修改报告.docx" `
  --input "论文.原始备份.docx" `
  --output-docx "论文_自动排版.docx" `
  --journal "IEEE TPEL"
```

## 期刊库维护

期刊条目保存在 `references/journals/journal_profiles.json`。新增期刊时至少填写：

- `id`：小写英文唯一标识；
- `name`、`short_name`、`publisher`；
- `official_guide_url`、`source_urls`、`retrieved_at`；
- `verification_status`：`official_page_fetched`、`official_search_snippet` 或 `official_template_selector`；
- `requirements`：从官方来源提取的版式要求；
- `profile_overrides`：可执行的保守 JSON 配置；
- `manual_review`：必须人工复核的事项。

新增后运行：

```powershell
python scripts/journal_library.py validate-library
```

## 安全与边界

- 不覆盖原稿；默认另存为新 DOCX，并保留备份。
- 不在仓库中提交用户论文、备份、运行产物、密码、Token 或个人账号信息。
- 不编造期刊参数；官方资料缺失时必须在报告中说明。
- 不把 Word 原生公式、图片公式或纯文本公式冒充 MathType 公式。
- 病句修改只做最小必要改动，不改变专业含义、数据、引用和结论。
- 图片只允许安全缩放和排版，不得裁剪关键信息或伪造清晰度。

## License

MIT License。详见 [LICENSE](LICENSE)。
