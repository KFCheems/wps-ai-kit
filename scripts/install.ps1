[CmdletBinding()]
param(
    [switch]$AutoStart,
    [switch]$StartNow
)

$ErrorActionPreference = 'Stop'
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$Root      = Split-Path -Parent $ScriptDir
$ExePath   = Join-Path $Root 'wps-ai-kit.exe'
if (-not (Test-Path $ExePath)) {
    $BuildExe = Join-Path $Root 'target\release\wps-ai-kit.exe'
    if (Test-Path $BuildExe) {
        Copy-Item $BuildExe $ExePath -Force
    } else {
        throw "wps-ai-kit.exe not found. Download a release zip or run 'cargo build --release' first."
    }
}

function Ok($m) { Write-Host "[+] $m" -ForegroundColor Green }

function New-Lnk {
    param([string]$Path, [string]$Target, [string]$WorkDir)
    $sh = New-Object -ComObject WScript.Shell
    $lnk = $sh.CreateShortcut($Path)
    $lnk.TargetPath = $Target
    $lnk.WorkingDirectory = $WorkDir
    $lnk.Save()
}

Write-Host '=== wps-ai-kit v1.0.0 install ===' -ForegroundColor Cyan

# 1) Create config.json from example if missing
$cfgPath = Join-Path $Root 'config.json'
$exPath  = Join-Path $Root 'config.example.json'
if (-not (Test-Path $cfgPath) -and (Test-Path $exPath)) {
    Copy-Item $exPath $cfgPath
    Ok "Created $cfgPath (edit it to set your OpenAI-compatible API or local GGUF model)"
}

# 2) Generate 192-bit local auth token & inject into addin/js/token.js
$tokPath = Join-Path $Root 'token.txt'
if (-not (Test-Path $tokPath) -or ((Get-Content $tokPath -Raw).Trim().Length -lt 32)) {
    $bytes = New-Object byte[] 24
    [System.Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($bytes)
    $tok = -join ($bytes | ForEach-Object { $_.ToString('x2') })
    [IO.File]::WriteAllText($tokPath, "$tok`n", (New-Object System.Text.UTF8Encoding($false)))
    Ok 'Generated 192-bit local auth token'
} else {
    $tok = (Get-Content $tokPath -Raw).Trim()
    Ok 'Local auth token ready'
}
$tokJs = Join-Path $Root 'addin\js\token.js'
[IO.File]::WriteAllText($tokJs, "window.WPS_LOCAL_TOKEN = `"$tok`";`n", (New-Object System.Text.UTF8Encoding($false)))

# 3) Deploy WPS JS Addin for Writer (wps), Spreadsheets (et), Presentation (wpp)
$jsaddons = Join-Path $env:APPDATA 'kingsoft\wps\jsaddons'
$addinDst = Join-Path $jsaddons 'WpsAiKit_1.0.0'
New-Item -ItemType Directory -Force -Path $jsaddons | Out-Null
if (Test-Path $addinDst) { Remove-Item $addinDst -Recurse -Force }
Copy-Item (Join-Path $Root 'addin') $addinDst -Recurse -Force

$publishXml = @'
<jsplugins>
  <jsplugin name="WpsAiKit" type="wps" url="WpsAiKit_1.0.0" version="1.0.0" enable="enable_dev" install="null" customDomain=""/>
  <jsplugin name="WpsAiKit" type="et" url="WpsAiKit_1.0.0" version="1.0.0" enable="enable_dev" install="null" customDomain=""/>
  <jsplugin name="WpsAiKit" type="wpp" url="WpsAiKit_1.0.0" version="1.0.0" enable="enable_dev" install="null" customDomain=""/>
</jsplugins>
'@
[IO.File]::WriteAllText((Join-Path $jsaddons 'publish.xml'), $publishXml, (New-Object System.Text.UTF8Encoding($false)))
Ok "Deployed WpsAiKit_1.0.0 (wps/et/wpp) to $addinDst"

# 4) Optional Startup shortcut (default OFF; wps-ai-kit.exe runs natively with zero console window)
$startupLnk = Join-Path ([Environment]::GetFolderPath('Startup')) 'WpsAiKit.lnk'
if ($AutoStart) {
    New-Lnk -Path $startupLnk -Target $ExePath -WorkDir $Root
    Ok "Enabled silent Startup autostart: $startupLnk"
} elseif (Test-Path $startupLnk) {
    Remove-Item $startupLnk -Force
}

if ($StartNow) {
    Start-Process -FilePath $ExePath -WorkingDirectory $Root
    Ok 'Started wps-ai-kit.exe silently in background'
}

Ok 'Done. Double-click wps-ai-kit.exe whenever you want to use AI/OCR in WPS.'
