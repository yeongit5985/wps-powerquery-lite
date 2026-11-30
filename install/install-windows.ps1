# Installs Power Query Lite into WPS (Windows), no Node.js needed.
# It copies the add-in to %APPDATA%\kingsoft\wps\jsaddons and registers it in publish.xml.
$ErrorActionPreference = 'Stop'
$name = 'PowerQueryLite'
$ver  = '1.3.1'
$src  = Split-Path -Parent $PSScriptRoot
$root = Join-Path $env:APPDATA 'kingsoft\wps\jsaddons'
$dest = Join-Path $root ("{0}_{1}" -f $name, $ver)

New-Item -ItemType Directory -Force -Path $root | Out-Null
# remove every older version, so WPS cannot load an old copy
Get-ChildItem -Path $root -Directory -Filter "$($name)_*" -ErrorAction SilentlyContinue | Remove-Item -Recurse -Force
New-Item -ItemType Directory -Force -Path $dest | Out-Null
foreach ($item in 'index.html', 'main.js', 'manifest.xml', 'ribbon.xml', 'js', 'ui', 'images') {
    Copy-Item -Recurse -Force (Join-Path $src $item) $dest
}

$xmlPath = Join-Path $root 'publish.xml'
$doc = New-Object System.Xml.XmlDocument
$text = ''
if (Test-Path $xmlPath) { $text = [System.IO.File]::ReadAllText($xmlPath) }
if ($text.Trim().Length -gt 0) { $doc.LoadXml($text) } else { $doc.LoadXml('<jsplugins></jsplugins>') }
foreach ($old in @($doc.DocumentElement.SelectNodes("*[@name='$name']"))) { [void]$doc.DocumentElement.RemoveChild($old) }
$node = $doc.CreateElement('jsplugin')
$node.SetAttribute('name', $name)
$node.SetAttribute('type', 'et')
$node.SetAttribute('url', ("{0}_{1}" -f $name, $ver))
$node.SetAttribute('version', $ver)
$node.SetAttribute('enable', 'enable_dev')
$node.SetAttribute('install', 'null')
$node.SetAttribute('customDomain', '')
[void]$doc.DocumentElement.AppendChild($node)
$doc.Save($xmlPath)

Write-Host "Installed to $dest"
Write-Host "Registered in $xmlPath"
Write-Host ""
Write-Host "Next steps:" -ForegroundColor Green
Write-Host " 1. Close ALL WPS windows (check Task Manager: no 'WPS Office' tasks left)."
Write-Host " 2. Open WPS Spreadsheets, go to Tools > WPS Add-ins."
Write-Host " 3. Click PowerQueryLite, click Enable, then OK. (WPS turns new add-ins off until you allow them.)"
Write-Host " 4. The 'Power Query Lite' tab appears. If not, restart WPS once more."
