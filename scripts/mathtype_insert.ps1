[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$Document,

    [Parameter(Mandatory = $true)]
    [string]$Equations,

    [string]$Output,

    [switch]$WhatIf
)

# 自动排版技能：通过 Word COM 与 MathType 插件把标记替换为 MathType 公式。
# 该脚本不会用 Word 原生 OMML 或图片冒充 MathType 公式。
# 若本机未安装/未加载 MathType，脚本会明确失败并保留可人工处理的标记。

$ErrorActionPreference = "Stop"

function Write-JsonResult {
    param([object]$Result, [string]$Path)
    $json = $Result | ConvertTo-Json -Depth 8
    if ($Path) {
        $fullPath = [System.IO.Path]::GetFullPath($Path)
        $parent = Split-Path -Parent $fullPath
        if ($parent -and -not (Test-Path -LiteralPath $parent)) {
            New-Item -ItemType Directory -Path $parent -Force | Out-Null
        }
        [System.IO.File]::WriteAllText($fullPath, $json, [System.Text.UTF8Encoding]::new($false))
    }
    Write-Output $json
}

function Find-MathTypeTemplate {
    param($Word)

    $loaded = @($Word.Templates | Where-Object { $_.Name -match "MathType|WordCmds|MT6|Design Science" })
    if ($loaded.Count -gt 0) {
        return $loaded[0]
    }

    $searchRoots = @(
        $env:ProgramFiles,
        ${env:ProgramFiles(x86)},
        $env:ProgramData,
        $env:LOCALAPPDATA
    ) | Where-Object { $_ -and (Test-Path -LiteralPath $_) }

    $patterns = @(
        "MathType*Commands*.dot*",
        "MathType*Commands*.dotm",
        "WordCmds.dot",
        "MathType 7 Commands for Word.dot",
        "MathType Commands for Word.dot"
    )

    foreach ($root in $searchRoots) {
        foreach ($pattern in $patterns) {
            $found = Get-ChildItem -LiteralPath $root -Recurse -Filter $pattern -ErrorAction SilentlyContinue | Select-Object -First 1
            if ($found) {
                try {
                    return $Word.Templates.LoadTemplate($found.FullName)
                }
                catch {
                    Write-Warning "加载 MathType 模板失败：$($found.FullName)；$($_.Exception.Message)"
                }
            }
        }
    }
    return $null
}

function Invoke-FirstMacro {
    param($Word, [string[]]$MacroNames)

    foreach ($name in $MacroNames) {
        try {
            $Word.Application.Run($name) | Out-Null
            return $name
        }
        catch {
            # 继续尝试下一个候选宏名。
        }
    }
    return $null
}

if (-not (Test-Path -LiteralPath $Document)) {
    throw "找不到 Word 文档：$Document"
}
if (-not (Test-Path -LiteralPath $Equations)) {
    throw "找不到公式清单：$Equations"
}

$equationData = Get-Content -LiteralPath $Equations -Raw -Encoding UTF8 | ConvertFrom-Json
$equationList = @($equationData)
if ($equationList.Count -eq 0) {
    throw "公式清单为空：$Equations"
}

if ($WhatIf) {
    [pscustomobject]@{
        status = "whatif"
        document = $Document
        equation_count = $equationList.Count
        equations = $equationList | ForEach-Object {
            [pscustomobject]@{
                id = $_.id
                marker = $_.marker
                mode = $_.mode
                latex_preview = ($_.latex -replace "`r?`n", " ").Substring(0, [Math]::Min(80, ($_.latex -replace "`r?`n", " ").Length))
            }
        }
    } | ConvertTo-Json -Depth 6
    return
}

$word = $null
$doc = $null
$results = New-Object System.Collections.Generic.List[object]
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $true
    $word.DisplayAlerts = 0

    $mtTemplate = Find-MathTypeTemplate -Word $word
    if (-not $mtTemplate) {
        throw "未检测到 MathType Word 插件。请先安装 MathType，并在 Word 中启用 MathType 模板后重试；不得用原生公式替代。"
    }

    $doc = $word.Documents.Open((Resolve-Path -LiteralPath $Document).Path)
    $toggleMacros = @(
        "MathTypeCommands.UILib.MTCommand_ToggleTeX",
        "MathTypeCommands.UILib.MTCommand_ToggleMathType",
        "MathTypeCommands.MTCommand_ToggleTeX",
        "MathTypeCommands.MTCommand_ToggleMathType"
    )
    $inlineMacros = @(
        "MathTypeCommands.UILib.MTCommand_InsertInlineEquation",
        "MathTypeCommands.MTCommand_InsertInlineEquation"
    )
    $displayMacros = @(
        "MathTypeCommands.UILib.MTCommand_InsertDisplayEquation",
        "MathTypeCommands.MTCommand_InsertDisplayEquation"
    )
    $numberedMacros = @(
        "MathTypeCommands.UILib.MTCommand_InsertRightNumberedEquation",
        "MathTypeCommands.MTCommand_InsertRightNumberedEquation"
    )

    foreach ($eq in $equationList) {
        $id = [string]$eq.id
        $marker = [string]$eq.marker
        $latex = [string]$eq.latex
        $mode = if ($eq.mode) { [string]$eq.mode } else { "inline" }
        $item = [ordered]@{
            id = $id
            marker = $marker
            mode = $mode
            status = "pending"
            macro = $null
            detail = ""
        }

        if (-not $marker -or -not $latex) {
            $item.status = "invalid"
            $item.detail = "缺少 marker 或 latex"
            $results.Add([pscustomobject]$item)
            continue
        }

        $range = $doc.Content
        $find = $range.Find
        $find.ClearFormatting()
        $find.Text = $marker
        $find.Forward = $true
        $find.Wrap = 0
        $found = $find.Execute()

        if (-not $found) {
            $item.status = "marker_not_found"
            $item.detail = "文档中未找到标记，可能已被替换或标记不一致"
            $results.Add([pscustomobject]$item)
            continue
        }

        $tex = if ($mode -eq "inline") { "`$" + $latex + "`$" } else { "\[`n" + $latex + "`n\]" }
        $range.Text = $tex
        $range.Select()

        $macroUsed = Invoke-FirstMacro -Word $word -MacroNames $toggleMacros
        if ($macroUsed) {
            $item.status = "inserted_via_toggle_tex"
            $item.macro = $macroUsed
            $item.detail = "已调用 MathType Toggle TeX；请在 Word 中目视确认公式和编号。"
        }
        else {
            $fallback = if ($mode -eq "inline") { $inlineMacros } elseif ($mode -eq "numbered") { $numberedMacros } else { $displayMacros }
            $macroUsed = Invoke-FirstMacro -Word $word -MacroNames $fallback
            if ($macroUsed) {
                $item.status = "manual_editor_required"
                $item.macro = $macroUsed
                $item.detail = "已打开 MathType 插入命令；需在 MathType 编辑器中粘贴/录入公式并点击 Insert。"
            }
            else {
                $item.status = "manual_required"
                $item.detail = "未能自动调用 MathType 宏；已保留 TeX 文本，请在 Word 中选中后使用 MathType Toggle TeX。"
            }
        }
        $results.Add([pscustomobject]$item)
    }

    $doc.Save()
    $summary = [pscustomobject]@{
        status = "completed_with_manual_check"
        document = $doc.FullName
        mathTypeTemplate = $mtTemplate.Name
        total = $results.Count
        inserted = @($results | Where-Object { $_.status -like "inserted*" }).Count
        manual = @($results | Where-Object { $_.status -like "manual*" }).Count
        failed = @($results | Where-Object { $_.status -in @("invalid", "marker_not_found") }).Count
        results = $results
    }
    Write-JsonResult -Result $summary -Path $Output
}
finally {
    if ($doc) {
        try { $doc.Close([bool]$false) } catch {}
    }
    if ($word) {
        try { $word.Quit() } catch {}
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
