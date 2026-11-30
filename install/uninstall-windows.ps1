# Removes Power Query Lite from WPS (Windows).
$ErrorActionPreference = 'Stop'
$name = 'PowerQueryLite'
$root = Join-Path $env:APPDATA 'kingsoft\wps\jsaddons'
Get-ChildItem -Path $root -Directory -Filter "$($name)_*" -ErrorAction SilentlyContinue | Remove-Item -Recurse -Force
$xmlPath = Join-Path $root 'publish.xml'
if (Test-Path $xmlPath) {
    $doc = New-Object System.Xml.XmlDocument
    $doc.LoadXml([System.IO.File]::ReadAllText($xmlPath))
    foreach ($old in @($doc.DocumentElement.SelectNodes("*[@name='$name']"))) { [void]$doc.DocumentElement.RemoveChild($old) }
    $doc.Save($xmlPath)
}
Write-Host "Power Query Lite removed. Restart WPS."
