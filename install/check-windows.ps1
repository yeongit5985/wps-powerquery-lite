# Power Query Lite - check script. It only READS information, it changes nothing.
# The result is shown here and copied to the clipboard, so you can paste it to Claude.
$out = New-Object System.Collections.Generic.List[string]
function Say($s) { $out.Add([string]$s); Write-Host $s }

Say "=== Power Query Lite check ==="
Say ("Windows: " + [Environment]::OSVersion.VersionString)

# 1. Where is WPS installed?
$office6 = $null
foreach ($cls in 'KET.Sheet.12', 'KWPS.Document.12') {
    foreach ($verb in 'open', 'new') {
        $k = "Registry::HKEY_CLASSES_ROOT\$cls\shell\$verb\command"
        try {
            $cmd = (Get-ItemProperty -Path $k -ErrorAction Stop).'(default)'
            Say "$cls $verb command: $cmd"
            if (-not $office6 -and $cmd -match '"([^"]+\.exe)"') { $office6 = Split-Path -Parent $Matches[1] }
            elseif (-not $office6 -and $cmd -match '^([^"]+?\.exe)') { $office6 = Split-Path -Parent $Matches[1] }
        } catch { }
    }
}
Say "office6 folder: $office6"

# 2. WPS version and add-in settings
if ($office6) {
    foreach ($f in 'cfgs\setup.cfg', 'cfgs\oem.ini') {
        $p = Join-Path $office6 $f
        if (Test-Path $p) {
            Say "--- $f ---"
            Get-Content $p -ErrorAction SilentlyContinue | Where-Object { $_ -match '^\s*\[|Version|JsApi|JSPlugins|Lang|Edition|Channel' } | ForEach-Object { Say $_ }
        } else { Say "--- $f : not found ---" }
    }
}

# 3. Add-in files
$root = Join-Path $env:APPDATA 'kingsoft\wps\jsaddons'
Say "--- jsaddons folder: $root ---"
if (Test-Path $root) {
    Get-ChildItem $root | ForEach-Object { Say ("  " + $_.Name) }
    $idx = (Get-ChildItem $root -Directory -Filter 'PowerQueryLite_*' | Select-Object -First 1 | ForEach-Object { Join-Path $_.FullName 'index.html' })
    Say ("index.html present: " + (Test-Path $idx))
    $px = Join-Path $root 'publish.xml'
    if (Test-Path $px) { Say "--- publish.xml ---"; Say ([System.IO.File]::ReadAllText($px)) }
} else { Say "  folder not found" }
$local = Join-Path $env:LOCALAPPDATA 'kingsoft\wps\jsaddons'
if (Test-Path $local) { Say "--- also found: $local ---"; Get-ChildItem $local | ForEach-Object { Say ("  " + $_.Name) } }

# 4. Is WPS still running in the background?
Say "--- WPS processes running now ---"
$procs = Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -match '^(wps|et|wpp|wpsoffice|wpscloudsvr|wpscenter|ksolaunch)$' }
if ($procs) { $procs | ForEach-Object { Say ("  " + $_.ProcessName + " (pid " + $_.Id + ")") } } else { Say "  none" }

try { ($out -join "`r`n") | Set-Clipboard; Write-Host ""; Write-Host "The result is copied. Paste it (Ctrl+V) in the chat with Claude." -ForegroundColor Green } catch { }
