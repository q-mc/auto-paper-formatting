# 期刊库维护说明

`journal_profiles.json` 是“自动排版”技能的内置期刊候选库。它用于：

1. 上传论文后生成期刊选择窗口；
2. 为已选择的期刊生成保守的 `format_profile.json`；
3. 记录官方来源、检索日期和人工复核项。

## 字段要求

| 字段 | 说明 |
|---|---|
| `id` | 小写英文唯一 ID，例如 `ieee-tpel`。 |
| `name` | 期刊全称。 |
| `short_name` | 窗口中展示的短名称。 |
| `publisher` | 出版社或学会。 |
| `disciplines` | 学科标签，用于搜索排序。 |
| `aliases` | 常用缩写、中文名或别名。 |
| `official_guide_url` | 官方投稿指南或作者须知 URL。 |
| `template_url` | 官方模板或模板选择器 URL。 |
| `source_urls` | 本次核实使用的全部官方来源。 |
| `retrieved_at` | 检索时间，ISO 8601 格式。 |
| `verification_status` | `official_page_fetched`、`official_search_snippet` 或 `official_template_selector`。 |
| `requirements` | 从官方来源提取的版式要求。 |
| `profile_overrides` | 可合并进 `format_profile.json` 的保守配置。 |
| `manual_review` | 执行前或投稿前必须人工复核的事项。 |

## 新增流程

1. 优先检索期刊官网、投稿系统、官方 PDF/DOCX 模板。
2. 记录来源 URL、检索日期、页面版本和未确认字段。
3. 只写入可由官方来源支持的参数；无法确认的字号、页数、参考文献格式不要编造。
4. 运行：

```powershell
python scripts/journal_library.py validate-library
```

5. 用以下命令检查搜索和配置生成：

```powershell
python scripts/journal_library.py select-options --query "期刊关键词" --limit 4
python scripts/journal_library.py init-profile --journal-id "新期刊ID" --output "test_profile.json"
```

## 重要原则

- 内置库是候选和保守默认，不替代官方最新模板。
- `official_search_snippet` 状态的条目在正式排版前应重新抓取原文。
- 期刊官方要求与用户明确要求冲突时，先向用户确认。
- 不在期刊库中保存用户论文、账号、密码、Token 或私有投稿系统信息。
