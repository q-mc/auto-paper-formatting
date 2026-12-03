# MathType 公式与图表排版

## 1. MathType 强制原则

用户明确要求公式使用 MathType 时，最终 DOCX 中的公式必须是 MathType OLE 对象或由 MathType 插件生成/转换的公式对象。以下情况均不能视为完成：

- 普通文本模拟公式，例如 `x^2 + y^2 = r^2`。
- Word 原生 OMML 公式且未按要求转换。
- 公式截图、图片或手写图片。
- 只生成 LaTeX 源码但未插入 Word。

若本机未安装 MathType、Word 未加载 MathType 插件、宏调用失败或需要人工在编辑器中录入，应保留公式标记和清单，在报告中明确状态为 `manual_required` 或 `manual_editor_required`。

## 2. 公式清单格式

创建 `equations.json`：

```json
[
  {
    "id": "E001",
    "marker": "@@MATH:E001@@",
    "latex": "\\frac{-b\\pm\\sqrt{b^2-4ac}}{2a}",
    "mode": "display",
    "number": "(1)",
    "location": "正文第 3 段，二次方程求根公式"
  }
]
```

`mode` 支持：

- `inline`：行内公式。
- `display`：独立展示公式。
- `numbered`：带右侧编号的展示公式。

`marker` 必须是论文中唯一、不会被正文误替换的占位符。

## 3. 插入流程

### 3.1 准备标记

由 Agent 在目标位置插入标记。若公式来自原文，应先保留原文备份；不要在未确认公式内容前直接删除原公式。

### 3.2 运行脚本

```powershell
powershell -ExecutionPolicy Bypass -File scripts/mathtype_insert.ps1 `
  -Document "论文_自动排版.docx" `
  -Equations "equations.json" `
  -Output "mathtype_results.json"
```

先做无 Word 试运行：

```powershell
powershell -ExecutionPolicy Bypass -File scripts/mathtype_insert.ps1 `
  -Document "论文_自动排版.docx" `
  -Equations "equations.json" `
  -WhatIf
```

### 3.3 脚本行为

脚本通过 Word COM 打开文档，查找标记，将其替换为 MathType Toggle TeX 可识别的定界文本：

- 行内：`$latex$`
- 展示：`\[latex\]`

随后尝试调用本机 MathType 宏。不同 MathType 版本的宏名可能不同，脚本内置候选宏名；若自动宏不可用，会保留 TeX 文本并输出人工处理状态。

### 3.4 人工确认

脚本完成后必须打开 DOCX 检查：

- 公式是否为 MathType 对象。
- 分式、上下标、根号、求和、积分和希腊字母是否正确。
- 行内公式是否与文字基线协调。
- 展示公式是否居中，编号是否右对齐。
- 公式编号是否与正文引用一致。
- 公式前后是否出现多余空段或分页问题。

## 4. 已有公式的处理

- MathType OLE 对象：优先用 MathType 的编辑/转换功能核对，不直接用 python-docx 删除。
- Word 原生 OMML：若 MathType 提供 Convert Equations，可在 Word 中使用 MathType 转换；自动转换失败时，由 Agent 提取公式语义并生成 `equations.json`，经用户确认后替换。
- 图片公式：不能自动还原为可编辑公式时，保留图片并在报告中提示用户提供公式源码或 MathType 文件。
- 纯文本公式：先由 Agent 转为 LaTeX，再走 MathType 插入流程；转换结果必须人工核对。

## 5. 图表排版规则

### 5.1 图片

- 保持原始宽高比，只在超出版心时等比缩小。
- 图片居中，避免图片两侧文字环绕造成错位；期刊要求环绕时再按要求设置。
- 不裁剪坐标轴、图例、标注、比例尺和数据标签。
- 图片宽度通常不超过版心；单栏图可按期刊栏宽设置。
- 图片过小时不强制放大，避免模糊；需要放大时在报告中提示分辨率风险。

### 5.2 图题

- 图题一般位于图片下方，居中或按期刊要求左对齐。
- 编号格式统一，例如“图 1”“Figure 1”。
- 图题与图片尽量保持在同一页；必要时调整图片大小或段落分页。
- 正文必须有“如图 1 所示”等引用，且编号顺序与出现顺序一致。

### 5.3 表格

- 表题一般位于表格上方。
- 表格居中，表头、数据和单位对齐方式统一。
- 优先采用期刊要求的三线表；没有明确要求时不使用鲜艳底色。
- 不随意合并单元格、删除行列或改变数据。
- 宽表可缩小字号、调整列宽或转为横向页，但不得丢失内容。

### 5.4 版面美观检查

完成后检查：

- 图片是否超出版心或压住文字。
- 图表是否孤行、跨页割裂或与题注分离。
- 公式是否与正文、编号处于同一页。
- 标题是否位于页底且后续内容被分页。
- 段落间距是否统一，避免连续空段造成白页。

无法安全自动调整的浮动对象、复杂文本框和分栏对象，应在修改报告中列为人工复核项。
