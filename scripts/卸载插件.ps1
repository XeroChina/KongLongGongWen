#Requires -Version 5.1
<#
.SYNOPSIS
    小恐龙公文排版助手绿色卸载脚本（仅清理当前用户 HKCU 注册表项，保留用户配置）。
.DESCRIPTION
    清理 Word 加载项注册项、VSTO 安全包含列表与 SolutionMetadata，不删除 presets.json 等用户配置。
    兼容 Windows PowerShell 5.1 与 PowerShell 7。
#>
[CmdletBinding()]
param(
    [string]$InstallDir = ''
)

$ErrorActionPreference = 'Stop'

function Get-ScriptDirectory {
    param([string]$OverrideDir)
    if (-not [string]::IsNullOrWhiteSpace($OverrideDir)) {
        return (Resolve-Path -LiteralPath $OverrideDir).Path
    }
    if (-not [string]::IsNullOrWhiteSpace($PSScriptRoot)) {
        return $PSScriptRoot
    }
    return (Split-Path -Parent $PSCommandPath)
}

function Get-DeterministicGuid {
    param([string]$SeedText)
    $md5 = [System.Security.Cryptography.MD5]::Create()
    try {
        $hash = $md5.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($SeedText))
        return ([Guid]::new($hash)).ToString('B')
    }
    finally {
        $md5.Dispose()
    }
}

function Ensure-GuidWithBraces {
    param([string]$GuidText)
    $value = $GuidText.Trim()
    if ($value.StartsWith('{') -and $value.EndsWith('}')) { return $value }
    return '{' + $value.Trim('{', '}') + '}'
}

function Remove-RegistryKeyIfExists {
    param([string]$Path)
    if (Test-Path -LiteralPath $Path) {
        Remove-Item -LiteralPath $Path -Recurse -Force
        Write-Host "已清理：$Path"
    }
}

$scriptDir = Get-ScriptDirectory -OverrideDir $InstallDir
$vstoPath = Join-Path $scriptDir '公文排版.vsto'

$solutionIds = New-Object System.Collections.Generic.List[string]
$addinKeyNames = New-Object System.Collections.Generic.List[string]
$addinKeyNames.Add('公文排版')

if (Test-Path -LiteralPath $vstoPath) {
    try {
        $manifest = New-Object System.Xml.XmlDocument
        $manifest.Load([System.IO.Path]::GetFullPath($vstoPath))

        $solutionIdNode = $manifest.SelectSingleNode("//*[local-name()='solutionId']")
        if ($null -ne $solutionIdNode -and -not [string]::IsNullOrWhiteSpace($solutionIdNode.InnerText)) {
            $solutionIds.Add((Ensure-GuidWithBraces -GuidText $solutionIdNode.InnerText))
        }

        $appAddInNode = $manifest.SelectSingleNode("//*[local-name()='appAddIn']")
        if ($null -ne $appAddInNode) {
            $keyAttr = $appAddInNode.Attributes['key']
            if ($null -ne $keyAttr -and -not [string]::IsNullOrWhiteSpace($keyAttr.Value)) {
                $addinKeyNames.Add($keyAttr.Value.Trim())
            }
        }
    }
    catch {
        Write-Warning "读取 公文排版.vsto 失败：$($_.Exception.Message)"
    }
}

$fallbackSolutionId = Ensure-GuidWithBraces -GuidText (Get-DeterministicGuid -SeedText 'KongLongGongWen|公文排版')
if (-not $solutionIds.Contains($fallbackSolutionId)) {
    $solutionIds.Add($fallbackSolutionId)
}

foreach ($keyName in ($addinKeyNames | Select-Object -Unique)) {
    Remove-RegistryKeyIfExists -Path "HKCU:\Software\Microsoft\Office\Word\Addins\$keyName"
}

$inclusionRoot = 'HKCU:\Software\Microsoft\VSTO\Security\Inclusion'
if (Test-Path -LiteralPath $inclusionRoot) {
    foreach ($solutionId in $solutionIds) {
        Remove-RegistryKeyIfExists -Path "$inclusionRoot\$solutionId"
    }

    # 清理指向本目录 公文排版.vsto 的残留包含项（兼容清单被移动或 SolutionId 变更的情况）
    $children = @(Get-ChildItem -LiteralPath $inclusionRoot -ErrorAction SilentlyContinue)
    foreach ($child in $children) {
        try {
            $urlValue = (Get-ItemProperty -LiteralPath $child.PSPath -Name 'Url' -ErrorAction SilentlyContinue).Url
            if (-not [string]::IsNullOrWhiteSpace($urlValue) -and $urlValue -like '*公文排版.vsto*') {
                Remove-RegistryKeyIfExists -Path $child.PSPath
            }
        }
        catch {
            Write-Warning "检查 VSTO Inclusion 项失败：$($_.Exception.Message)"
        }
    }
}

$solutionMetadataRoot = 'HKCU:\Software\Microsoft\VSTO\SolutionMetadata'
if (Test-Path -LiteralPath $solutionMetadataRoot) {
    foreach ($solutionId in $solutionIds) {
        Remove-RegistryKeyIfExists -Path "$solutionMetadataRoot\$solutionId"
    }

    # 清理父键下 路径→GUID 映射值属性
    try {
        $metadataItem = Get-Item -LiteralPath $solutionMetadataRoot
        $propertyNames = @($metadataItem.GetValueNames())
        foreach ($propertyName in $propertyNames) {
            if ([string]::IsNullOrEmpty($propertyName)) { continue }
            $propertyValue = $metadataItem.GetValue($propertyName, $null, 'DoNotExpandEnvironmentNames')
            $nameMatches = $propertyName -like '*公文排版.vsto*'
            $valueMatches = ($null -ne $propertyValue) -and ($solutionIds -contains [string]$propertyValue)
            if ($nameMatches -or $valueMatches) {
                Remove-ItemProperty -LiteralPath $solutionMetadataRoot -Name $propertyName -Force
                Write-Host "已清理映射值：$propertyName"
            }
        }
    }
    catch {
        Write-Warning "清理 SolutionMetadata 路径映射失败：$($_.Exception.Message)"
    }
}

Write-Host '卸载完成：已清理当前用户的 Word 加载项与 VSTO 注册信息。' -ForegroundColor Green
Write-Host '用户配置文件（presets.json 与 UserData 目录）已保留，未被删除。'

$wordProcesses = @(Get-Process -Name 'WINWORD' -ErrorAction SilentlyContinue)
if ($wordProcesses.Count -gt 0) {
    Write-Host '检测到 Microsoft Word 正在运行，请完全关闭所有 Word 窗口后重新启动 Word 使卸载生效。' -ForegroundColor Yellow
}
