# WPS 超链接书签 - 卸载脚本
# 作用：从当前用户的 WPS 加载项目录移除 WPSLinker（表格）与 WPSLinkerWord（文字）加载项，不影响其它加载项。

$addonName = "WPSLinker"
$wordAddonName = "WPSLinkerWord"
$jsAddons  = Join-Path $env:APPDATA "kingsoft\wps\jsaddons"

if (Test-Path $jsAddons) {
    Get-ChildItem -Path $jsAddons -ErrorAction SilentlyContinue | Where-Object {
        $_.PSIsContainer -and ($_.Name -like "${addonName}_*" -or $_.Name -like "${wordAddonName}_*")
    } | ForEach-Object {
        Remove-Item -Recurse -Force $_.FullName -ErrorAction SilentlyContinue
    }

    $publishPath = Join-Path $jsAddons "publish.xml"
    if (Test-Path $publishPath) {
        try {
            $doc = New-Object System.Xml.XmlDocument
            $doc.Load($publishPath)
            $root = $doc.DocumentElement
            if ($root -and $root.Name -eq "jsplugins") {
                foreach ($node in @($root.SelectNodes("jsplugin"))) {
                    $nodeName = $node.GetAttribute("name")
                    $nodeUrl = $node.GetAttribute("url")
                    if ($nodeName -eq $addonName -or $nodeName -eq $wordAddonName -or $nodeUrl -like "${addonName}_*" -or $nodeUrl -like "${wordAddonName}_*") {
                        [void]$root.RemoveChild($node)
                    }
                }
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
            }
        } catch {
            Write-Host "更新 publish.xml 失败，可手动删除其中 name=`"$addonName`" 或 name=`"$wordAddonName`" 的条目。" -ForegroundColor Yellow
        }
    }
}

Write-Host "已卸载 WPS 超链接书签（表格与文字）。请完全退出并重新启动 WPS。" -ForegroundColor Green
