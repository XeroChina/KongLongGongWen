#Requires -Version 5.1
<#
.SYNOPSIS
    小恐龙公文排版助手绿色免管理员注册脚本（仅写入当前用户 HKCU）。
.DESCRIPTION
    动态读取脚本同目录 公文排版.vsto 中的 SolutionId 与公钥，写入 Word 加载项与 VSTO 安全包含列表。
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

function ConvertTo-RsaKeyValueXml {
    param([byte[]]$PublicKeyBlob)
    if ($null -eq $PublicKeyBlob -or $PublicKeyBlob.Length -lt 20) { return $null }
    try {
        $magic = [System.Text.Encoding]::ASCII.GetString($PublicKeyBlob, 8, 4)
        if ($magic -ne 'RSA1') { return $null }

        $bitLen = [BitConverter]::ToUInt32($PublicKeyBlob, 12)
        $modLen = [int]($bitLen / 8)
        if ($modLen -le 0 -or $PublicKeyBlob.Length -lt (20 + $modLen)) { return $null }

        $modLittle = New-Object byte[] $modLen
        [Array]::Copy($PublicKeyBlob, 20, $modLittle, 0, $modLen)
        [Array]::Reverse($modLittle)
        $modulus = [Convert]::ToBase64String($modLittle)

        $expBytes = New-Object byte[] 4
        [Array]::Copy($PublicKeyBlob, 16, $expBytes, 0, 4)
        [Array]::Reverse($expBytes)
        $start = 0
        while ($start -lt ($expBytes.Length - 1) -and $expBytes[$start] -eq 0) { $start++ }
        $exponent = [Convert]::ToBase64String($expBytes, $start, $expBytes.Length - $start)

        return "<RSAKeyValue><Modulus>$modulus</Modulus><Exponent>$exponent</Exponent></RSAKeyValue>"
    }
    catch {
        return $null
    }
}

function Get-RsaKeyValueFromCertificate {
    param([string]$CerPath)
    if (-not (Test-Path -LiteralPath $CerPath)) { return $null }
    try {
        $cert = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2($CerPath)
        $rsa = $null
        try {
            $rsa = $cert.GetRSAPublicKey()
        }
        catch {
            $rsa = $null
        }
        if ($null -eq $rsa) {
            try { $rsa = $cert.PublicKey.Key } catch { $rsa = $null }
        }
        if ($null -eq $rsa) { return $null }
        $parameters = $rsa.ExportParameters($false)
        $modulus = [Convert]::ToBase64String($parameters.Modulus)
        $exponent = [Convert]::ToBase64String($parameters.Exponent)
        return "<RSAKeyValue><Modulus>$modulus</Modulus><Exponent>$exponent</Exponent></RSAKeyValue>"
    }
    catch {
        return $null
    }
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

$scriptDir = Get-ScriptDirectory -OverrideDir $InstallDir
$vstoPath = Join-Path $scriptDir '公文排版.vsto'

if (-not (Test-Path -LiteralPath $vstoPath)) {
    Write-Host "未找到清单文件：$vstoPath" -ForegroundColor Red
    Write-Host "请将本脚本与 公文排版.vsto 放在同一目录后重新运行。" -ForegroundColor Yellow
    exit 1
}

$vstoFullPath = [System.IO.Path]::GetFullPath($vstoPath)
$forwardPath = $vstoFullPath -replace '\\', '/'
$manifestUrl = 'file:///' + $forwardPath
$manifestRegValue = $manifestUrl + '|vstolocal'

$manifest = New-Object System.Xml.XmlDocument
$manifest.Load($vstoFullPath)

# SolutionId：优先读取 .vsto 中的 solutionId，缺失时生成固定确定性 GUID
$solutionId = ''
$solutionIdNode = $manifest.SelectSingleNode("//*[local-name()='solutionId']")
if ($null -ne $solutionIdNode) {
    $solutionId = $solutionIdNode.InnerText.Trim()
}
if ([string]::IsNullOrWhiteSpace($solutionId)) {
    $solutionId = Get-DeterministicGuid -SeedText 'KongLongGongWen|公文排版'
}
$solutionId = Ensure-GuidWithBraces -GuidText $solutionId

# 加载项注册键名：读取 .vsto 中 appAddIn 的 key，缺省使用 公文排版
$addinKeyName = '公文排版'
$appAddInNode = $manifest.SelectSingleNode("//*[local-name()='appAddIn']")
if ($null -ne $appAddInNode) {
    $keyAttr = $appAddInNode.Attributes['key']
    if ($null -ne $keyAttr -and -not [string]::IsNullOrWhiteSpace($keyAttr.Value)) {
        $addinKeyName = $keyAttr.Value.Trim()
    }
}

# 描述：优先读取 .vsto 中的 description
$description = '小恐龙公文排版助手 for Word'
$descriptionNode = $manifest.SelectSingleNode("//*[local-name()='description']")
if ($null -ne $descriptionNode -and -not [string]::IsNullOrWhiteSpace($descriptionNode.InnerText)) {
    $description = $descriptionNode.InnerText.Trim()
}

# 公钥：优先读取 .vsto 中的 RSA <RSAKeyValue> / <PublicKey>，其次读取 <assemblyIdentity> 属性，最后回退到 DLL 强名称或同目录 .cer
$rsaXml = $null
$modNode = $manifest.SelectSingleNode("//*[local-name()='Modulus']")
$expNode = $manifest.SelectSingleNode("//*[local-name()='Exponent']")
if ($null -ne $modNode -and $null -ne $expNode) {
    $modulusText = $modNode.InnerText.Trim()
    $exponentText = $expNode.InnerText.Trim()
    if (-not [string]::IsNullOrWhiteSpace($modulusText) -and -not [string]::IsNullOrWhiteSpace($exponentText)) {
        $rsaXml = "<RSAKeyValue><Modulus>$modulusText</Modulus><Exponent>$exponentText</Exponent></RSAKeyValue>"
    }
}

if ([string]::IsNullOrWhiteSpace($rsaXml)) {
    $publicKeyNode = $manifest.SelectSingleNode("//*[local-name()='PublicKey']")
    if ($null -ne $publicKeyNode) {
        $publicKeyText = $publicKeyNode.InnerText.Trim()
        if ($publicKeyText.StartsWith('<')) {
            $rsaXml = $publicKeyText
        }
        elseif (-not [string]::IsNullOrWhiteSpace($publicKeyText)) {
            try {
                $blob = [Convert]::FromBase64String($publicKeyText)
                $rsaXml = ConvertTo-RsaKeyValueXml -PublicKeyBlob $blob
            }
            catch {
                $rsaXml = $null
            }
        }
    }
}

if ([string]::IsNullOrWhiteSpace($rsaXml)) {
    $identityNode = $manifest.SelectSingleNode("//*[local-name()='assemblyIdentity']")
    if ($null -ne $identityNode) {
        $publicKeyAttr = $identityNode.Attributes['publicKey']
        if ($null -eq $publicKeyAttr) { $publicKeyAttr = $identityNode.Attributes['PublicKey'] }
        if ($null -ne $publicKeyAttr -and -not [string]::IsNullOrWhiteSpace($publicKeyAttr.Value)) {
            $attrValue = $publicKeyAttr.Value.Trim()
            if ($attrValue.StartsWith('<')) {
                $rsaXml = $attrValue
            }
            else {
                try {
                    $blob = [Convert]::FromBase64String($attrValue)
                    $rsaXml = ConvertTo-RsaKeyValueXml -PublicKeyBlob $blob
                }
                catch {
                    $rsaXml = $null
                }
            }
        }
    }
}

if ([string]::IsNullOrWhiteSpace($rsaXml)) {
    $dllPath = Join-Path $scriptDir '公文排版.dll'
    if (Test-Path -LiteralPath $dllPath) {
        try {
            $assemblyName = [System.Reflection.AssemblyName]::GetAssemblyName($dllPath)
            $publicKeyBlob = $assemblyName.GetPublicKey()
            if ($null -ne $publicKeyBlob -and $publicKeyBlob.Length -gt 0) {
                $rsaXml = ConvertTo-RsaKeyValueXml -PublicKeyBlob $publicKeyBlob
            }
        }
        catch {
            Write-Warning "读取 公文排版.dll 强名称公钥失败：$($_.Exception.Message)"
        }
    }
}

if ([string]::IsNullOrWhiteSpace($rsaXml)) {
    $cerFiles = @(Get-ChildItem -LiteralPath $scriptDir -Filter '*.cer' -ErrorAction SilentlyContinue)
    foreach ($cerFile in $cerFiles) {
        $rsaXml = Get-RsaKeyValueFromCertificate -CerPath $cerFile.FullName
        if (-not [string]::IsNullOrWhiteSpace($rsaXml)) { break }
    }
}

if ([string]::IsNullOrWhiteSpace($rsaXml)) {
    Write-Host '未能从 公文排版.vsto / 公文排版.dll / 同目录 .cer 中解析出公钥，注册中止。' -ForegroundColor Red
    Write-Host '请确认发布包完整（包含 .vsto、.dll 与证书文件）。' -ForegroundColor Yellow
    exit 1
}

$addinRegPath = "HKCU:\Software\Microsoft\Office\Word\Addins\$addinKeyName"
$inclusionRegPath = "HKCU:\Software\Microsoft\VSTO\Security\Inclusion\$solutionId"
$solutionMetadataRoot = 'HKCU:\Software\Microsoft\VSTO\SolutionMetadata'
$solutionMetadataPath = "$solutionMetadataRoot\$solutionId"

try {
    if (-not (Test-Path -LiteralPath $addinRegPath)) {
        New-Item -Path $addinRegPath -Force | Out-Null
    }
    New-ItemProperty -LiteralPath $addinRegPath -Name 'Description' -Value $description -PropertyType String -Force | Out-Null
    New-ItemProperty -LiteralPath $addinRegPath -Name 'FriendlyName' -Value '小恐龙公文排版助手' -PropertyType String -Force | Out-Null
    New-ItemProperty -LiteralPath $addinRegPath -Name 'LoadBehavior' -Value 3 -PropertyType DWord -Force | Out-Null
    New-ItemProperty -LiteralPath $addinRegPath -Name 'Manifest' -Value $manifestRegValue -PropertyType String -Force | Out-Null

    if (-not (Test-Path -LiteralPath $inclusionRegPath)) {
        New-Item -Path $inclusionRegPath -Force | Out-Null
    }
    New-ItemProperty -LiteralPath $inclusionRegPath -Name 'Url' -Value $manifestUrl -PropertyType String -Force | Out-Null
    New-ItemProperty -LiteralPath $inclusionRegPath -Name 'PublicKey' -Value $rsaXml -PropertyType String -Force | Out-Null

    if (-not (Test-Path -LiteralPath $solutionMetadataRoot)) {
        New-Item -Path $solutionMetadataRoot -Force | Out-Null
    }
    if (-not (Test-Path -LiteralPath $solutionMetadataPath)) {
        New-Item -Path $solutionMetadataPath -Force | Out-Null
    }
    New-ItemProperty -LiteralPath $solutionMetadataPath -Name 'PreferredClr' -Value 'v4.0.30319' -PropertyType String -Force | Out-Null
    New-ItemProperty -LiteralPath $solutionMetadataRoot -Name $vstoFullPath -Value $solutionId -PropertyType String -Force | Out-Null
}
catch {
    Write-Host "写入注册表失败：$($_.Exception.Message)" -ForegroundColor Red
    exit 1
}

Write-Host '注册成功（仅当前用户，无需管理员权限）。' -ForegroundColor Green
Write-Host "加载项清单：$manifestRegValue"
Write-Host "解决方案 ID：$solutionId"

$wordProcesses = @(Get-Process -Name 'WINWORD' -ErrorAction SilentlyContinue)
if ($wordProcesses.Count -gt 0) {
    Write-Host ''
    Write-Host '检测到 Microsoft Word 正在运行，请先完全关闭所有 Word 窗口并重新启动 Word 使插件生效。' -ForegroundColor Yellow
}
else {
    Write-Host '请重新打开 Microsoft Word，在顶部菜单栏查看「公文」选项卡。' -ForegroundColor Green
}
