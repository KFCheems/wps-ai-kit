$ErrorActionPreference = 'Continue'
function Ok($m) { Write-Host "[+] $m" -ForegroundColor Green }

Write-Host '=== wps-ai-kit uninstall ===' -ForegroundColor Cyan

Get-Process -Name 'wps-ai-kit' -ErrorAction SilentlyContinue | Stop-Process -Force
$llama = Get-NetTCPConnection -State Listen -LocalPort 8099 -ErrorAction SilentlyContinue
if ($llama) { Stop-Process -Id $llama.OwningProcess -Force -ErrorAction SilentlyContinue }
Ok 'Stopped running background processes'

$startupLnk = Join-Path ([Environment]::GetFolderPath('Startup')) 'WpsAiKit.lnk'
if (Test-Path $startupLnk) { Remove-Item $startupLnk -Force; Ok 'Removed Startup shortcut' }

$jsaddons = Join-Path $env:APPDATA 'kingsoft\wps\jsaddons'
$addinDst = Join-Path $jsaddons 'WpsAiKit_1.0.0'
if (Test-Path $addinDst) { Remove-Item $addinDst -Recurse -Force; Ok 'Removed WPS addin' }

$pub = Join-Path $jsaddons 'publish.xml'
if (Test-Path $pub) {
    $txt = Get-Content $pub -Raw
    if ($txt -match 'WpsAiKit') { Remove-Item $pub -Force; Ok 'Removed publish.xml' }
}

Ok 'Uninstall complete.'
