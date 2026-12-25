# WPS 超链接书签 - 离线安装脚本
# 作用：把 addin 目录复制到当前用户的 WPS 加载项目录，并在 publish.xml 中注册
#       WPS 表格（type=et）与 WPS 文字（type=wps）两个加载项。
# 不需要管理员权限，不会改动 WPS 安装目录，也不会影响已有的其它加载项。

$ErrorActionPreference = "Stop"

$addonName = "WPSLinker"
$wordAddonName = "WPSLinkerWord"
$version   = "1.4.1"
$folder    = "${addonName}_${version}"
$wordFolder = "${wordAddonName}_${version}"
$jsAddons  = Join-Path $env:APPDATA "kingsoft\wps\jsaddons"
$source    = $PSScriptRoot
if (-not $source) {
    $source = Split-Path -Parent $MyInvocation.MyCommand.Path
}
$target    = Join-Path $jsAddons $folder
$wordTarget = Join-Path $jsAddons $wordFolder

Write-Host "=============================================="
Write-Host " WPS 超链接书签 $version - 安装到 WPS 功能区"
Write-Host "=============================================="

if (-not (Test-Path $jsAddons)) {
    New-Item -ItemType Directory -Path $jsAddons | Out-Null
}

# 清理旧版本目录，避免多个版本同时出现在加载项列表里
Get-ChildItem -Path $jsAddons -ErrorAction SilentlyContinue | Where-Object {
    $_.PSIsContainer -and ($_.Name -like "${addonName}_*" -or $_.Name -like "${wordAddonName}_*")
} | ForEach-Object {
    if ($_.Name -ne $folder -and $_.Name -ne $wordFolder) {
        Remove-Item -Recurse -Force $_.FullName -ErrorAction SilentlyContinue
    }
}

function Install-AddonFolder {
    param([string]$DestPath)
    if (Test-Path $DestPath) {
        Remove-Item -Recurse -Force $DestPath -ErrorAction SilentlyContinue
    }
    if (-not (Test-Path $DestPath)) {
        New-Item -ItemType Directory -Path $DestPath | Out-Null
    }
    # 复制加载项文件（安装脚本自身不复制进加载项目录）
    Copy-Item -Path (Join-Path $source "*") -Destination $DestPath -Recurse -Force
    foreach ($extra in @("install.bat", "install.ps1", "uninstall.bat", "uninstall.ps1", "README.md")) {
        $extraPath = Join-Path $DestPath $extra
        if (Test-Path $extraPath) {
            Remove-Item -Force $extraPath
        }
    }
}

Install-AddonFolder $target
Install-AddonFolder $wordTarget

# 合并写入 publish.xml：保留用户已有的其它加载项，只更新本加载项的条目
$publishPath = Join-Path $jsAddons "publish.xml"
$doc = $null
if (Test-Path $publishPath) {
    try {
        $candidate = New-Object System.Xml.XmlDocument
        $candidate.Load($publishPath)
        if ($candidate.DocumentElement -and $candidate.DocumentElement.Name -eq "jsplugins") {
            $doc = $candidate
        }
    } catch {
        $doc = $null
    }
    if (-not $doc) {
        $backup = "$publishPath.bak"
        Copy-Item -Path $publishPath -Destination $backup -Force
        Write-Host "原有 publish.xml 无法解析，已备份为：$backup" -ForegroundColor Yellow
    }
}

if (-not $doc) {
    $doc = New-Object System.Xml.XmlDocument
    $decl = $doc.CreateXmlDeclaration("1.0", "UTF-8", $null)
    [void]$doc.AppendChild($decl)
    $root = $doc.CreateElement("jsplugins")
    [void]$doc.AppendChild($root)
}

$root = $doc.DocumentElement
foreach ($node in @($root.SelectNodes("jsplugin"))) {
    $nodeName = $node.GetAttribute("name")
    $nodeUrl = $node.GetAttribute("url")
    if ($nodeName -eq $addonName -or $nodeName -eq $wordAddonName -or $nodeUrl -like "${addonName}_*" -or $nodeUrl -like "${wordAddonName}_*") {
        [void]$root.RemoveChild($node)
    }
}

function Add-JsPluginEntry {
    param($Document, $RootElement, [string]$Name, [string]$Type, [string]$Url)
    $plugin = $Document.CreateElement("jsplugin")
    $plugin.SetAttribute("name", $Name)
    $plugin.SetAttribute("type", $Type)
    $plugin.SetAttribute("url", $Url)
    $plugin.SetAttribute("version", $version)
    $plugin.SetAttribute("enable", "enable_dev")
    $plugin.SetAttribute("install", "null")
    [void]$RootElement.AppendChild($plugin)
}

Add-JsPluginEntry $doc $root $addonName "et" $folder
Add-JsPluginEntry $doc $root $wordAddonName "wps" $wordFolder

$settings = New-Object System.Xml.XmlWriterSettings
$settings.Indent = $true
$settings.IndentChars = "  "
$settings.Encoding = New-Object System.Text.UTF8Encoding($false)
$writer = [System.Xml.XmlWriter]::Create($publishPath, $settings)
try {
    $doc.Save($writer)
} finally {
    $writer.Close()
}

Write-Host ""
Write-Host "安装完成！" -ForegroundColor Green
Write-Host "  表格加载项目录：$target"
Write-Host "  文字加载项目录：$wordTarget"
Write-Host "  配置文件：      $publishPath"
Write-Host ""
Write-Host "下一步：请【完全退出并重新启动 WPS】：" -ForegroundColor Yellow
Write-Host "  - 表格：打开任意表格文件，在功能区找到【超链接书签】，点击【书签面板】，"
Write-Host "    选择目标工作簿、分表，再点【插入到当前单元格】。"
Write-Host "  - 文字：打开任意文档，在功能区找到【超链接书签】，点击【书签面板】，"
Write-Host "    选择目标文档、书签，再点【插入到当前位置】。"
Write-Host ""

$running = @()
foreach ($procName in @("et", "wps")) {
    if (Get-Process -Name $procName -ErrorAction SilentlyContinue) {
        $running += $procName
    }
}
if ($running.Count -gt 0) {
    Write-Host "检测到 WPS 正在运行，请先保存文件并完全退出 WPS，再重新打开。" -ForegroundColor Yellow
}
