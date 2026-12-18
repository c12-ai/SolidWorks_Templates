param(
    [switch]$NoMouseGestures,
    [switch]$NoHoleWizard,
    [switch]$NoPause
)

$ErrorActionPreference = "Stop"

function Wait-BeforeExit {
    if (-not $NoPause.IsPresent) {
        Write-Host ""
        Read-Host "按 Enter 退出"
    }
}

trap {
    Write-Host ""
    Write-Host "生成失败：" -ForegroundColor Red
    Write-Host $_.Exception.Message -ForegroundColor Red
    Write-Host ""
    Write-Host "请按 README 的流程处理："
    Write-Host "1. 先用 SOLIDWORKS Copy Settings Wizard 导出当前设置。"
    Write-Host "2. 把导出的 .sldreg 放到本脚本所在的工具文件夹。"
    Write-Host "3. 再运行本脚本。"
    Wait-BeforeExit
    exit 1
}

function Get-ProviderPath([string]$PathValue) {
    return (Resolve-Path -LiteralPath $PathValue).ProviderPath
}

function Get-SolidWorksVersion([string]$Text, [string]$PathLabel, [switch]$AllowMissing) {
    $match = [regex]::Match($Text, "HKEY_CURRENT_USER\\Software\\SolidWorks\\(SOLIDWORKS \d{4})(?:\\|\])")
    if ($match.Success) {
        return $match.Groups[1].Value
    }

    if ($AllowMissing.IsPresent) {
        return $null
    }

    throw "无法从 $PathLabel 中识别 SOLIDWORKS 版本。请用 SOLIDWORKS Copy Settings Wizard 导出包含系统选项/快捷键/菜单自定义的设置备份，而不是只导出通用项。"
}

function Get-RegSections([string]$Text) {
    $pattern = "(?ms)^\[(?<key>[^\]]+)\]\r?\n(?<body>.*?)(?=^\[|\z)"
    return [regex]::Matches($Text, $pattern)
}

function Get-RegPreamble([string]$Text) {
    $first = [regex]::Match($Text, "(?m)^\[")
    if ($first.Success) {
        return $Text.Substring(0, $first.Index)
    }
    return $Text
}

function ConvertTo-RegBlock($Match) {
    $key = $Match.Groups["key"].Value
    $body = $Match.Groups["body"].Value.TrimEnd()
    return "[$key]`r`n$body`r`n"
}

function Get-SectionBlock([string]$Text, [string]$Key) {
    foreach ($section in Get-RegSections $Text) {
        if ($section.Groups["key"].Value -ieq $Key) {
            return ConvertTo-RegBlock $section
        }
    }
    return $null
}

function Set-RegValueLine([string]$SectionBlock, [string]$ValueLine) {
    $nameMatch = [regex]::Match($ValueLine, '^"(?<name>[^"]+)"=')
    if (-not $nameMatch.Success) {
        return $SectionBlock
    }

    $name = [regex]::Escape($nameMatch.Groups["name"].Value)
    $pattern = '(?m)^"' + $name + '"=.*$'

    if ([regex]::IsMatch($SectionBlock, $pattern)) {
        return [regex]::Replace($SectionBlock, $pattern, [System.Text.RegularExpressions.MatchEvaluator]{ param($m) $ValueLine }, 1)
    }

    return $SectionBlock.TrimEnd() + "`r`n" + $ValueLine + "`r`n"
}

function Get-RegValueLine([string]$SectionBlock, [string]$ValueName) {
    $pattern = '(?m)^"' + [regex]::Escape($ValueName) + '"=.*$'
    $match = [regex]::Match($SectionBlock, $pattern)
    if ($match.Success) {
        return $match.Value.TrimEnd()
    }
    return $null
}

function Get-RegValueText([string]$ValueLine) {
    $match = [regex]::Match($ValueLine, '^"[^"]+"="(?<value>.*)"$')
    if ($match.Success) {
        return $match.Groups["value"].Value
    }
    return $null
}

function New-MergedFileLocationLine([string]$ValueName, [string]$UserLine, [string]$RecipeLine, [string]$RootPath) {
    $recipeValue = Get-RegValueText $RecipeLine
    if ($null -eq $recipeValue) {
        return $RecipeLine
    }

    $escapedRoot = $RootPath.Replace("\", "\\")
    $forwardRoot = $RootPath.Replace("\", "/")
    $userValue = ""
    if ($UserLine) {
        $existingValue = Get-RegValueText $UserLine
        if ($null -ne $existingValue) {
            $userValue = $existingValue
        }
    }

    $merged = New-Object System.Collections.Generic.List[string]
    foreach ($entry in ($userValue -split ";")) {
        if ([string]::IsNullOrWhiteSpace($entry)) { continue }
        if ($entry.IndexOf("templates-sw", [System.StringComparison]::OrdinalIgnoreCase) -ge 0) { continue }
        if ($entry.IndexOf("C12_SolidWorksTemplate", [System.StringComparison]::OrdinalIgnoreCase) -ge 0) { continue }
        if (-not $merged.Contains($entry)) { $merged.Add($entry) }
    }

    foreach ($entry in ($recipeValue -split ";")) {
        if ([string]::IsNullOrWhiteSpace($entry)) { continue }
        $isC12Entry = $entry.IndexOf($escapedRoot, [System.StringComparison]::OrdinalIgnoreCase) -ge 0 -or
            $entry.IndexOf($forwardRoot, [System.StringComparison]::OrdinalIgnoreCase) -ge 0
        if ($isC12Entry -and -not $merged.Contains($entry)) { $merged.Add($entry) }
    }

    if ($merged.Count -eq 0) {
        foreach ($entry in ($recipeValue -split ";")) {
            if ([string]::IsNullOrWhiteSpace($entry)) { continue }
            if (-not $merged.Contains($entry)) { $merged.Add($entry) }
        }
    }

    return '"' + $ValueName + '"="' + (($merged.ToArray()) -join ";") + '"'
}

function Update-TemplatePaths([string]$Text, [string]$RootPath) {
    $escapedBackslashRoot = $RootPath.Replace("\", "\\")
    $forwardRoot = $RootPath.Replace("\", "/")

    $result = $Text
    $result = $result -replace "D:\\\\Desktop\\\\templates-sw", $escapedBackslashRoot
    $result = $result -replace "D:\\\\C12_SolidWorksTemplate", $escapedBackslashRoot
    $result = $result -replace "d:/desktop/templates-sw", $forwardRoot.ToLowerInvariant()
    $result = $result -replace "d:/c12_solidworkstemplate", $forwardRoot.ToLowerInvariant()
    return $result
}

function Should-ReplaceSection([string]$Key, [string]$BaseKey, [bool]$IncludeMouseGestures, [bool]$IncludeHoleWizard) {
    if ($Key -ieq "$BaseKey\Document Templates") { return $true }
    if ($Key.StartsWith("$BaseKey\User Defined Macros", [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
    if ($Key.StartsWith("$BaseKey\Customization\Macros", [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
    if ($Key.StartsWith("$BaseKey\Customization\tPlate", [System.StringComparison]::OrdinalIgnoreCase) -and $Key.IndexOf("\Custom Accelerators", [System.StringComparison]::OrdinalIgnoreCase) -ge 0) { return $true }
    if ($Key.StartsWith("$BaseKey\User Interface\CommandManager", [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
    if ($Key.StartsWith("$BaseKey\User Interface\Toolbars", [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
    if ($Key.StartsWith("$BaseKey\User Interface\General-Bar", [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
    if ($Key -ieq "$BaseKey\User Interface\General") { return $true }
    if ($IncludeMouseGestures -and $Key.StartsWith("$BaseKey\User Interface\Settings\Mouse Gestures", [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
    if ($IncludeHoleWizard -and $Key.StartsWith("$BaseKey\Hole Wizard", [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
    return $false
}

function Find-UserBackup([string]$ToolDir) {
    $candidates = Get-ChildItem -LiteralPath $ToolDir -File -Filter "*.sldreg" |
        Where-Object { $_.Name -notlike "C12_restore_*" -and $_.Name -notlike "C12设置配方*" } |
        Sort-Object LastWriteTime -Descending

    if ($candidates.Count -eq 0) {
        throw "工具文件夹中没有找到用户当前设置备份。请先用 SOLIDWORKS Copy Settings Wizard 导出当前设置，并把 .sldreg 放到工具文件夹。"
    }

    if ($candidates.Count -gt 1) {
        Write-Host "检测到多个用户备份，自动使用最新的：$($candidates[0].Name)"
    }

    return $candidates[0].FullName
}

function Find-RecipeBackup([string]$BackupDir) {
    $candidates = Get-ChildItem -LiteralPath $BackupDir -File -Filter "*.sldreg" | Sort-Object LastWriteTime -Descending
    if ($candidates.Count -eq 0) {
        throw "备份设置文件夹中没有找到 C12 配方备份。"
    }

    if ($candidates.Count -gt 1) {
        throw "备份设置文件夹中存在多个 .sldreg。请只保留一个 C12 配方备份，避免脚本选错。"
    }

    return $candidates[0].FullName
}

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$repoRoot = Split-Path -Parent $scriptDir
$backupDir = Join-Path $repoRoot "备份设置"
$resolvedRoot = (Get-ProviderPath $repoRoot).TrimEnd("\")
$userBackupPath = Get-ProviderPath (Find-UserBackup $scriptDir)
$recipeBackupPath = Get-ProviderPath (Find-RecipeBackup $backupDir)

$userText = Get-Content -LiteralPath $userBackupPath -Raw -Encoding Default
$recipeText = Get-Content -LiteralPath $recipeBackupPath -Raw -Encoding Default

$targetVersion = Get-SolidWorksVersion $userText $userBackupPath -AllowMissing
$recipeVersion = Get-SolidWorksVersion $recipeText $recipeBackupPath
if (-not $targetVersion) {
    $targetVersion = $recipeVersion
    $userBackupLength = (Get-Item -LiteralPath $userBackupPath).Length
    Write-Host "警告：用户底本没有包含 SOLIDWORKS 版本分支，已使用配方版本 $targetVersion 继续。" -ForegroundColor Yellow
    Write-Host "当前底本文件：$userBackupPath" -ForegroundColor Yellow
    Write-Host "当前底本大小：$userBackupLength 字节。完整设置备份通常会明显大于几百字节。" -ForegroundColor Yellow
    Write-Host "这说明设置向导实际只导出了少量通用项；生成仍可继续，但保留的本机设置会较少。" -ForegroundColor Yellow
    Write-Host "建议打开 SOLIDWORKS 一次并关闭后，重新用设置向导导出完整设置。" -ForegroundColor Yellow
    Write-Host ""
}
$baseKey = "HKEY_CURRENT_USER\Software\SolidWorks\$targetVersion"

$recipeText = $recipeText.Replace($recipeVersion, $targetVersion)
$recipeText = Update-TemplatePaths $recipeText $resolvedRoot

$includeMouseGestures = -not $NoMouseGestures.IsPresent
$includeHoleWizard = -not $NoHoleWizard.IsPresent

$sectionsToAppend = New-Object System.Collections.Generic.List[string]
foreach ($section in Get-RegSections $recipeText) {
    $key = $section.Groups["key"].Value
    if (Should-ReplaceSection $key $baseKey $includeMouseGestures $includeHoleWizard) {
        $sectionsToAppend.Add((ConvertTo-RegBlock $section))
    }
}

$preamble = Get-RegPreamble $userText
$outputParts = New-Object System.Collections.Generic.List[string]
$outputParts.Add($preamble.TrimEnd() + "`r`n`r`n")

foreach ($section in Get-RegSections $userText) {
    $key = $section.Groups["key"].Value
    if (-not (Should-ReplaceSection $key $baseKey $includeMouseGestures $includeHoleWizard) -and $key -ine "$baseKey\ExtReferences") {
        $outputParts.Add((ConvertTo-RegBlock $section) + "`r`n")
    }
}

$userExtKey = "$baseKey\ExtReferences"
$userExtBlock = Get-SectionBlock $userText $userExtKey
$recipeExtBlock = Get-SectionBlock $recipeText $userExtKey

if ($recipeExtBlock) {
    if (-not $userExtBlock) {
        $userExtBlock = "[$userExtKey]`r`n"
    }

    $fileLocationValues = @(
        "Document Template Folders",
        "Sheet Format Folders",
        "Macro Folders",
        "Custom Property Folders",
        "Weldment Profile Folders",
        "Material Database Folders",
        "Content Manager Folders"
    )

    foreach ($valueName in $fileLocationValues) {
        $recipeValueLine = Get-RegValueLine $recipeExtBlock $valueName
        if ($recipeValueLine) {
            $userValueLine = Get-RegValueLine $userExtBlock $valueName
            $mergedValueLine = New-MergedFileLocationLine $valueName $userValueLine $recipeValueLine $resolvedRoot
            $userExtBlock = Set-RegValueLine $userExtBlock $mergedValueLine
        }
    }

    # Add the bundled native BOM without copying the author's installation path.
    $bomTemplate = Join-Path $resolvedRoot "BOM\C12_工程图.sldbomtbt"
    if (Test-Path -LiteralPath $bomTemplate -PathType Leaf) {
        $bomKey = "BOM Template Folders"
        $userLine = Get-RegValueLine $userExtBlock $bomKey
        $bomLine = '"BOM Template Folders"="' + (Split-Path $bomTemplate).Replace("\", "\\") + '"'
        $mergedLine = New-MergedFileLocationLine $bomKey $userLine $bomLine $resolvedRoot
        $userExtBlock = Set-RegValueLine $userExtBlock $mergedLine
    }

    $outputParts.Add($userExtBlock.TrimEnd() + "`r`n`r`n")
}

foreach ($block in $sectionsToAppend) {
    $outputParts.Add($block.TrimEnd() + "`r`n`r`n")
}

$timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
$outputFile = Join-Path $scriptDir "C12_restore_$targetVersion`_$timestamp.sldreg"
$outputText = ($outputParts -join "").TrimEnd() + "`r`n"
Set-Content -LiteralPath $outputFile -Value $outputText -Encoding Default

Write-Host "已生成需要导入的 C12 恢复备份："
Write-Host $outputFile
Write-Host ""
Write-Host "底本：$userBackupPath"
Write-Host "配方：$recipeBackupPath"
Write-Host "模板目录：$resolvedRoot"
Write-Host "SOLIDWORKS 版本：$targetVersion"
Write-Host "同步鼠标笔势：$includeMouseGestures"
Write-Host "同步异形孔默认选项：$includeHoleWizard"
Write-Host ""
Write-Host "下一步：关闭 SOLIDWORKS，用 Copy Settings Wizard 恢复上面生成的 C12_restore_*.sldreg。"
Wait-BeforeExit
